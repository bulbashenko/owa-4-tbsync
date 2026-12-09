/**
 * What a one-way (server → Thunderbird) sync has to do, as pure functions.
 *
 * Runs under `node --test`. The apply step is the caller's; keeping the
 * decision separate is what lets it be tested without Thunderbird.
 *
 * Both planners follow the same rules:
 *   - an item on the server and not here is created;
 *   - an item on both whose stamp differs is rewritten;
 *   - an item here and not on the server is removed - but only when the
 *     server's answer is known to be complete. A truncated answer proves
 *     nothing is gone, and acting on it would delete real items;
 *   - a duplicate on either side is resolved deterministically: the server's
 *     first copy wins, and every extra local copy is removed.
 */

/**
 * @param {Array<{key: string, stamp: string}>} remote  what the server has now
 * @param {Array<{localId: string, key: string|null, stamp: string|null}>} local
 *   what the Thunderbird target holds; `key` null means "not ours"
 * @param {{complete?: boolean}} [opts]
 * @returns {{create: string[], update: Array<{key: string, localId: string}>,
 *   remove: string[], unchanged: number}}
 */
export function planMirror(remote, local, { complete = true } = {}) {
  const wanted = new Map();
  for (const r of remote) if (!wanted.has(r.key)) wanted.set(r.key, r);

  const have = new Map(); // key → first local copy
  const remove = [];
  for (const l of local) {
    if (l.key == null) continue; // not ours: never touched
    if (have.has(l.key)) {
      remove.push(l.localId); // duplicate copy of an item we already hold
      continue;
    }
    have.set(l.key, l);
  }

  const create = [];
  const update = [];
  let unchanged = 0;
  for (const [key, r] of wanted) {
    const l = have.get(key);
    if (!l) create.push(key);
    else if (l.stamp !== r.stamp) update.push({ key, localId: l.localId });
    else unchanged++;
  }

  if (complete) {
    for (const [key, l] of have) if (!wanted.has(key)) remove.push(l.localId);
  }
  return { create, update, remove, unchanged };
}

/** Days before / after today that a calendar mirrors. */
export const WINDOW_PAST_DAYS = 30;
export const WINDOW_FUTURE_DAYS = 180;

/** The [start, end) window synced around `now`, on UTC day boundaries. */
export function syncWindow(now = new Date()) {
  const day = 24 * 3600 * 1000;
  const start = new Date(now.getTime() - WINDOW_PAST_DAYS * day);
  start.setUTCHours(0, 0, 0, 0);
  const end = new Date(now.getTime() + WINDOW_FUTURE_DAYS * day);
  end.setUTCHours(0, 0, 0, 0);
  return { start, end };
}
