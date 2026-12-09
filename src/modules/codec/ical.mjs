/**
 * Exchange calendar item → iCalendar, and back out of the cache.
 *
 * Pure: runs under `node --test`.
 *
 * Timed events are written in UTC (the provider declares UTC support), so no
 * VTIMEZONE needs to be shipped. All-day events use DATE values taken from the
 * mailbox-local date Exchange returns, so they do not shift across midnight.
 *
 * Every item we write carries two private properties:
 *
 *   X-OWA-CHANGEKEY  Exchange's ChangeKey: when it is unchanged the item is
 *                    unchanged, and the sync leaves it alone.
 *   X-OWA-CODEC      the version of this codec. Bump CODEC_VERSION whenever
 *                    `eventToIcal`'s output changes, so items already in a
 *                    calendar are rewritten on the next sync.
 *
 * Keeping them on the item rather than in a side index means the calendar
 * itself is the only state: a calendar the user emptied, or one rebound to a
 * new folder session, simply resyncs in full.
 */

export const CODEC_VERSION = 1;

/** Escape a TEXT value (RFC 5545 §3.3.11). */
export function escapeText(value) {
  return String(value)
    .replace(/\\/g, "\\\\")
    .replace(/\r?\n/g, "\\n")
    .replace(/[,;]/g, (c) => "\\" + c);
}

/** Fold a content line at 75 octets (RFC 5545 §3.1). */
export function foldLine(line) {
  const enc = new TextEncoder();
  if (enc.encode(line).length <= 75) return line;
  const out = [];
  let chunk = "";
  let size = 0;
  for (const ch of line) {
    const len = enc.encode(ch).length;
    // The first line holds 75 octets, continuation lines 74 after their space.
    if (size + len > (out.length ? 74 : 75)) {
      out.push(chunk);
      chunk = "";
      size = 0;
    }
    chunk += ch;
    size += len;
  }
  out.push(chunk);
  return out.join("\r\n ");
}

/** Undo line folding. */
export function unfold(text) {
  return String(text ?? "").replace(/\r?\n[ \t]/g, "");
}

/** Date → "YYYYMMDDTHHMMSSZ". */
export function utcStamp(date) {
  return date
    .toISOString()
    .replace(/\.\d{3}Z$/, "Z")
    .replace(/[-:]/g, "");
}

/** "2026-12-08T00:00:00+01:00" → "20261208" (the date as Exchange wrote it). */
export function localDate(isoString) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(isoString);
  if (!m) throw new Error(`Unparseable date: ${isoString}`);
  return `${m[1]}${m[2]}${m[3]}`;
}

const TRANSP = { Free: "TRANSPARENT", WorkingElsewhere: "TRANSPARENT" };
const CLASS = { Private: "PRIVATE", Confidential: "CONFIDENTIAL" };

/** Quote a parameter value; DQUOTE is not allowed inside, so drop it. */
function quoteParam(value) {
  return `"${String(value).replace(/"/g, "")}"`;
}

/**
 * @param {import("../owa/calendar.mjs").OwaEvent} ev
 * @param {string} uid  stable UID for this occurrence
 * @param {Date} [now]  DTSTAMP, injectable for tests
 */
export function eventToIcal(ev, uid, now = new Date()) {
  const lines = [
    "BEGIN:VCALENDAR",
    "VERSION:2.0",
    "PRODID:-//OWA-4-TbSync//Outlook on the web calendar//EN",
    "BEGIN:VEVENT",
    `UID:${uid}`,
    `DTSTAMP:${utcStamp(now)}`,
  ];
  if (ev.allDay) {
    lines.push(`DTSTART;VALUE=DATE:${localDate(ev.start)}`);
    lines.push(`DTEND;VALUE=DATE:${localDate(ev.end)}`);
  } else {
    lines.push(`DTSTART:${utcStamp(new Date(ev.start))}`);
    lines.push(`DTEND:${utcStamp(new Date(ev.end))}`);
  }
  lines.push(`SUMMARY:${escapeText(ev.subject || "(no subject)")}`);
  if (ev.location) lines.push(`LOCATION:${escapeText(ev.location)}`);
  if (ev.preview) lines.push(`DESCRIPTION:${escapeText(ev.preview)}`);
  // ORGANIZER's value must be a URI, so an organizer with no address is left out.
  if (ev.organizer?.email) {
    const cn = ev.organizer.name ? `;CN=${quoteParam(ev.organizer.name)}` : "";
    lines.push(`ORGANIZER${cn}:mailto:${ev.organizer.email}`);
  }
  lines.push(`TRANSP:${TRANSP[ev.freeBusy] || "OPAQUE"}`);
  if (CLASS[ev.sensitivity]) lines.push(`CLASS:${CLASS[ev.sensitivity]}`);
  if (ev.cancelled) lines.push("STATUS:CANCELLED");
  else if (ev.freeBusy === "Tentative") lines.push("STATUS:TENTATIVE");
  else lines.push("STATUS:CONFIRMED");
  lines.push(`X-OWA-CHANGEKEY:${escapeText(ev.changeKey || "")}`);
  lines.push(`X-OWA-CODEC:${CODEC_VERSION}`);
  lines.push("END:VEVENT", "END:VCALENDAR");
  return lines.map(foldLine).join("\r\n") + "\r\n";
}

/**
 * The bookkeeping we stamped on a cached item, or nulls for an item we did
 * not write (or whose properties Thunderbird dropped - it is then rewritten,
 * which costs a write and nothing else).
 */
export function readStamps(ical) {
  const text = unfold(ical);
  const changeKey = /^X-OWA-CHANGEKEY(?:;[^:]*)?:(.*)$/m.exec(text)?.[1];
  const codec = /^X-OWA-CODEC(?:;[^:]*)?:(\d+)/m.exec(text)?.[1];
  return {
    changeKey: changeKey == null ? null : unescapeText(changeKey.trim()),
    codec: codec == null ? null : Number(codec),
  };
}

function unescapeText(value) {
  return value.replace(/\\([\\;,nN])/g, (_, c) =>
    c === "n" || c === "N" ? "\n" : c,
  );
}

/**
 * Stable, URI-safe UID for an Exchange item id. Occurrence ids of a
 * recurring series differ per occurrence, so each becomes its own event.
 */
export async function uidFor(exchangeId) {
  const digest = await crypto.subtle.digest(
    "SHA-256",
    new TextEncoder().encode(exchangeId),
  );
  const hex = [...new Uint8Array(digest)]
    .map((b) => b.toString(16).padStart(2, "0"))
    .join("");
  return `${hex.slice(0, 40)}@owa4tbsync`;
}
