/**
 * Outlook on the web persona → Thunderbird contact.
 *
 * Pure: runs under `node --test`.
 *
 * FindPeople answers with "personas", Outlook's merged view of a person. Two
 * shapes come out of here:
 *
 *   - flat contact properties (DisplayName, PrimaryEmail, …), which is what an
 *     MV2 `addressBooks.provider.onSearchRequest` answer is made of - the GAL;
 *   - a vCard 4.0 string, for contacts synced into a real address book.
 *
 * A synced vCard carries two private properties:
 *
 *   X-OWA-ID    the persona id: which server contact this card mirrors.
 *   X-OWA-HASH  a hash of the card as we wrote it. Personas have no
 *               ChangeKey, so "did it change?" is answered by comparing what
 *               we would write now with what we wrote last time.
 */

/** True for a real SMTP address (has @, not a LegacyExchangeDN "/o=…"). */
function isSmtp(addr) {
  return typeof addr === "string" && addr.includes("@") && !addr.startsWith("/");
}

/**
 * The SMTP address of one persona email entry. EX/LegacyExchangeDN contacts
 * keep the real address in `OriginalDisplayName`.
 */
function smtpOfEntry(e) {
  if (!e || typeof e !== "object") return isSmtp(e) ? e : "";
  if (isSmtp(e.EmailAddress)) return e.EmailAddress;
  if (isSmtp(e.OriginalDisplayName)) return e.OriginalDisplayName;
  return "";
}

/** Every distinct SMTP address of a persona, in the order Outlook gave them. */
export function personaEmails(p) {
  const out = [];
  const add = (v) => {
    if (v && !out.some((x) => x.toLowerCase() === v.toLowerCase())) out.push(v);
  };
  for (const e of Array.isArray(p?.EmailAddresses) ? p.EmailAddresses : []) {
    add(smtpOfEntry(e));
  }
  add(smtpOfEntry(p?.EmailAddress));
  // Last resort: a SIP IM address often equals the SMTP address.
  if (!out.length && typeof p?.ImAddress === "string") {
    const sip = p.ImAddress.replace(/^SIP:/i, "");
    if (isSmtp(sip)) add(sip);
  }
  return out;
}

function firstNumber(list) {
  if (!Array.isArray(list)) return "";
  for (const x of list) {
    const n = x?.Number ?? x?.Value?.Number ?? x?.NormalizedNumber;
    if (n) return String(n);
  }
  return "";
}

/**
 * Normalise a persona into flat contact fields, or null when it carries
 * neither a name nor an address.
 * @returns {null | {id: string, DisplayName: string, PrimaryEmail?: string,
 *   SecondEmail?: string, FirstName?: string, LastName?: string,
 *   JobTitle?: string, Company?: string, Department?: string,
 *   WorkPhone?: string, CellularNumber?: string, HomePhone?: string}}
 */
export function personaToContact(p) {
  const emails = personaEmails(p);
  const name = p?.DisplayName || emails[0] || "";
  if (!name) return null;

  const c = {
    // A persona without an id (rare; GAL entries in some tenants) is keyed by
    // its address, which is stable enough for a mirror of it.
    id: p?.PersonaId?.Id || (emails[0] ? `smtp:${emails[0].toLowerCase()}` : `name:${name}`),
    DisplayName: name,
  };
  if (emails[0]) c.PrimaryEmail = emails[0];
  if (emails[1]) c.SecondEmail = emails[1];
  if (p.GivenName) c.FirstName = p.GivenName;
  if (p.Surname) c.LastName = p.Surname;
  if (p.Title) c.JobTitle = p.Title;
  if (p.CompanyName) c.Company = p.CompanyName;
  const dept = Array.isArray(p.Departments) ? p.Departments[0] : p.Department;
  if (typeof dept === "string" && dept) c.Department = dept;
  else if (dept?.Value) c.Department = dept.Value;
  const work =
    firstNumber(p.BusinessPhoneNumbers) || firstNumber(p.Phones) || firstNumber(p.PhoneNumbers);
  if (work) c.WorkPhone = work;
  const cell = firstNumber(p.MobilePhones);
  if (cell) c.CellularNumber = cell;
  const home = firstNumber(p.HomePhones);
  if (home) c.HomePhone = home;
  return c;
}

/** Flat properties for a GAL search answer (the MV2 provider shape). */
export function toSearchResult(c) {
  const { id: _id, ...props } = c;
  return props;
}

/** Escape a value for a vCard text field (RFC 6350 §3.4). */
function esc(value) {
  return String(value)
    .replace(/\\/g, "\\\\")
    .replace(/\r?\n/g, "\\n")
    .replace(/,/g, "\\,")
    .replace(/;/g, "\\;");
}

/** The card body we would write for a contact, without the hash line. */
function cardLines(c) {
  const lines = ["BEGIN:VCARD", "VERSION:4.0"];
  lines.push(`FN:${esc(c.DisplayName || c.PrimaryEmail || "Unknown")}`);
  if (c.LastName || c.FirstName) {
    lines.push(`N:${esc(c.LastName || "")};${esc(c.FirstName || "")};;;`);
  }
  if (c.PrimaryEmail) lines.push(`EMAIL;PREF=1;TYPE=work:${esc(c.PrimaryEmail)}`);
  if (c.SecondEmail) lines.push(`EMAIL:${esc(c.SecondEmail)}`);
  if (c.WorkPhone) lines.push(`TEL;TYPE="work,voice":${esc(c.WorkPhone)}`);
  if (c.CellularNumber) lines.push(`TEL;TYPE="cell,voice":${esc(c.CellularNumber)}`);
  if (c.HomePhone) lines.push(`TEL;TYPE="home,voice":${esc(c.HomePhone)}`);
  if (c.JobTitle) lines.push(`TITLE:${esc(c.JobTitle)}`);
  if (c.Company || c.Department) {
    lines.push(
      `ORG:${esc(c.Company || "")}` + (c.Department ? `;${esc(c.Department)}` : ""),
    );
  }
  lines.push(`X-OWA-ID:${esc(c.id)}`);
  return lines;
}

async function shortHash(text) {
  const digest = await crypto.subtle.digest(
    "SHA-256",
    new TextEncoder().encode(text),
  );
  return [...new Uint8Array(digest).slice(0, 8)]
    .map((b) => b.toString(16).padStart(2, "0"))
    .join("");
}

/**
 * The vCard for a synced contact, and the hash it is stamped with.
 * @returns {Promise<{vCard: string, hash: string}>}
 */
export async function contactToVCard(c) {
  const lines = cardLines(c);
  const hash = await shortHash(lines.join("\n"));
  lines.push(`X-OWA-HASH:${hash}`, "END:VCARD");
  return { vCard: lines.join("\r\n"), hash };
}

/** Undo vCard line folding. */
function unfold(text) {
  return String(text ?? "").replace(/\r?\n[ \t]/g, "");
}

function unesc(value) {
  return value.replace(/\\([\\;,nN])/g, (_, ch) =>
    ch === "n" || ch === "N" ? "\n" : ch,
  );
}

/** The bookkeeping on a card we wrote, or nulls for one we did not. */
export function readCardStamps(vCard) {
  const text = unfold(vCard);
  // Property names are case-insensitive, and Thunderbird may write them back
  // in either case or with a group prefix.
  const id = /^(?:[\w-]+\.)?X-OWA-ID(?:;[^:]*)?:(.*)$/im.exec(text)?.[1];
  const hash = /^(?:[\w-]+\.)?X-OWA-HASH(?:;[^:]*)?:(.*)$/im.exec(text)?.[1];
  return {
    id: id == null ? null : unesc(id.trim()),
    hash: hash == null ? null : hash.trim(),
  };
}
