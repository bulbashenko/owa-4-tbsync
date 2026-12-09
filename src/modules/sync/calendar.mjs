/**
 * Mirror the user's Exchange calendar into a read-only Thunderbird calendar.
 *
 * One-way, server → Thunderbird, for a rolling window around today (see
 * `plan.mjs`). Server data is written to the calendar's cache
 * (`<id>#cache`): that is how a provider puts items into its own calendar
 * without them coming back as user edits.
 *
 * Items carry X-OWA-CHANGEKEY / X-OWA-CODEC (see `codec/ical.mjs`), so an
 * unchanged event is left alone.
 */

import * as calendarStore from "../../vendor/tbsync/calendar.mjs";
import { ok, warning } from "../../vendor/tbsync/provider.mjs";
import { CODEC_VERSION, eventToIcal, readStamps, uidFor } from "../codec/ical.mjs";
import { fetchCalendarView } from "../owa/calendar.mjs";
import { planMirror, syncWindow } from "./plan.mjs";

/** What a cached item's stamps must equal for it to count as current. */
const stampOf = (changeKey, codec) => `${codec}:${changeKey}`;

/**
 * @param {{provider: import("../owa-provider.mjs").OwaProvider,
 *   accountId: string, folderId: string, targetID: string, user: string}} args
 */
export async function syncCalendar({ provider, accountId, folderId, targetID, user }) {
  const throwIfCancelled = () => provider.throwIfCancelled(accountId);
  const cache = calendarStore.cacheId(targetID);

  provider.reportSyncState({ accountId, folderId, syncState: "send" });
  const { start, end } = syncWindow();
  const { events, complete } = await fetchCalendarView({ user, accountId, start, end });

  provider.reportSyncState({ accountId, folderId, syncState: "eval" });
  const icals = new Map();
  const remote = [];
  for (const ev of events) {
    const uid = await uidFor(ev.exchangeId);
    if (icals.has(uid)) continue; // Exchange listed the same item twice
    icals.set(uid, eventToIcal(ev, uid));
    remote.push({ key: uid, stamp: stampOf(ev.changeKey, CODEC_VERSION) });
  }
  const local = (await calendarStore.listItems(cache, "event")).map((it) => {
    const s = readStamps(it.item);
    // An item without our stamp is still ours: this calendar holds nothing
    // else. Keying it by its id lets the plan replace or remove it.
    return { localId: it.id, key: it.id, stamp: stampOf(s.changeKey, s.codec) };
  });

  const plan = planMirror(remote, local, { complete });
  const itemsTotal = plan.create.length + plan.update.length + plan.remove.length;
  let itemsDone = 0;
  const step = () => {
    itemsDone++;
    if (itemsDone % 20 === 0 || itemsDone === itemsTotal) {
      provider.reportProgress({ accountId, folderId, itemsDone, itemsTotal });
    }
  };

  provider.reportSyncState({ accountId, folderId, syncState: "sync" });
  let failed = 0;
  // On the cache, creating an item whose id exists replaces it, so a changed
  // event is written exactly like a new one.
  for (const key of [...plan.create, ...plan.update.map((u) => u.key)]) {
    throwIfCancelled();
    await calendarStore
      .createItem(cache, { id: key, type: "event", ical: icals.get(key) })
      .catch((err) => {
        failed++;
        provider.reportEventLog({
          level: "debug",
          accountId,
          folderId,
          message: `[calendar] write of ${key} failed: ${err?.message ?? err}`,
        });
      });
    step();
  }
  for (const localId of plan.remove) {
    throwIfCancelled();
    await calendarStore.deleteItem(cache, localId).catch(() => failed++);
    step();
  }

  const summary =
    `${remote.length} events: +${plan.create.length} ` +
    `~${plan.update.length} -${plan.remove.length}`;
  provider.reportEventLog({ level: "info", accountId, folderId, message: `[calendar] ${summary}` });
  if (failed) return warning(`${failed} event(s) could not be written`, summary);
  if (!complete) {
    return warning(
      "The calendar has more events in the sync window than Exchange returns at once; nothing was removed",
      summary,
    );
  }
  return ok(summary);
}
