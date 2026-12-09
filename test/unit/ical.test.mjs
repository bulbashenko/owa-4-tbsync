import { test } from "node:test";
import assert from "node:assert/strict";
import {
  CODEC_VERSION,
  eventToIcal,
  foldLine,
  readStamps,
  uidFor,
  unfold,
} from "../../src/modules/codec/ical.mjs";
import { toEvent } from "../../src/modules/owa/calendar.mjs";

const NOW = new Date("2026-12-09T10:00:00Z");

const item = {
  ItemId: { Id: "AAMkAD=", ChangeKey: "DwAAABYAAAA;x,y" },
  Subject: "Weekly sync; budget, Q1",
  Start: "2026-12-10T09:00:00+01:00",
  End: "2026-12-10T09:30:00+01:00",
  Location: { DisplayName: "Room 4" },
  Organizer: { Mailbox: { Name: "Jane \"JD\" Doe", EmailAddress: "jane@contoso.com" } },
  LegacyFreeBusyStatus: "Busy",
  Sensitivity: "Private",
  Preview: "Line one\nLine two",
};

test("timed events are written in UTC with escaped text", () => {
  const ical = eventToIcal(toEvent(item), "uid-1", NOW);
  const text = unfold(ical);
  assert.match(text, /^DTSTART:20261210T080000Z$/m);
  assert.match(text, /^DTEND:20261210T083000Z$/m);
  assert.match(text, /^SUMMARY:Weekly sync\\; budget\\, Q1$/m);
  assert.match(text, /^DESCRIPTION:Line one\\nLine two$/m);
  assert.match(text, /^ORGANIZER;CN="Jane JD Doe":mailto:jane@contoso.com$/m);
  assert.match(text, /^CLASS:PRIVATE$/m);
  assert.match(text, /^STATUS:CONFIRMED$/m);
  assert.ok(ical.endsWith("END:VCALENDAR\r\n"));
});

test("all-day events keep the mailbox-local date", () => {
  const ev = toEvent({
    ...item,
    IsAllDayEvent: true,
    Start: "2026-12-24T00:00:00+01:00",
    End: "2026-12-25T00:00:00+01:00",
  });
  const text = unfold(eventToIcal(ev, "u", NOW));
  assert.match(text, /^DTSTART;VALUE=DATE:20261224$/m);
  assert.match(text, /^DTEND;VALUE=DATE:20261225$/m);
});

test("stamps round-trip, even when folded", () => {
  const longKey = "K".repeat(200) + ";,";
  const ev = { ...toEvent(item), changeKey: longKey };
  const ical = eventToIcal(ev, "u", NOW);
  for (const line of ical.split("\r\n")) {
    assert.ok(new TextEncoder().encode(line).length <= 75, line);
  }
  assert.deepEqual(readStamps(ical), { changeKey: longKey, codec: CODEC_VERSION });
});

test("an item we did not write has no stamps", () => {
  assert.deepEqual(readStamps("BEGIN:VEVENT\r\nUID:x\r\nEND:VEVENT"), {
    changeKey: null,
    codec: null,
  });
});

test("folding respects multi-byte characters", () => {
  const line = "SUMMARY:" + "ж".repeat(60);
  const folded = foldLine(line);
  assert.equal(unfold(folded), line);
  for (const part of folded.split("\r\n")) {
    assert.ok(new TextEncoder().encode(part).length <= 75);
  }
});

test("UIDs are stable and distinct per Exchange id", async () => {
  const a = await uidFor("occurrence-1");
  assert.equal(a, await uidFor("occurrence-1"));
  assert.notEqual(a, await uidFor("occurrence-2"));
  assert.match(a, /^[0-9a-f]{40}@owa4tbsync$/);
});

test("items without an id or times are skipped", () => {
  assert.equal(toEvent({ Subject: "x" }), null);
  assert.equal(toEvent({ ItemId: { Id: "a" }, Start: "2026-01-01T00:00:00Z" }), null);
});
