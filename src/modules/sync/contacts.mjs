/**
 * Mirror the user's Exchange Contacts folder into a Thunderbird address book.
 *
 * One-way, server → Thunderbird. Cards we wrote carry X-OWA-ID / X-OWA-HASH
 * (see `codec/contact.mjs`), so a sync touches only what changed. A card
 * without X-OWA-ID was not written by us and is never touched.
 */

import * as addressBook from "../../vendor/tbsync/address-book.mjs";
import { ok, warning } from "../../vendor/tbsync/provider.mjs";
import { contactToVCard, readCardStamps } from "../codec/contact.mjs";
import { fetchPersonalContacts } from "../owa/people.mjs";
import { planMirror } from "./plan.mjs";

/**
 * @param {{provider: import("../owa-provider.mjs").OwaProvider,
 *   accountId: string, folderId: string, targetID: string, user: string}} args
 */
export async function syncContacts({ provider, accountId, folderId, targetID, user }) {
  const throwIfCancelled = () => provider.throwIfCancelled(accountId);

  provider.reportSyncState({ accountId, folderId, syncState: "send" });
  const { contacts, complete } = await fetchPersonalContacts({
    user,
    accountId,
    throwIfCancelled,
  });

  provider.reportSyncState({ accountId, folderId, syncState: "eval" });
  const cards = new Map();
  const remote = [];
  for (const c of contacts) {
    if (cards.has(c.id)) continue;
    const { vCard, hash } = await contactToVCard(c);
    cards.set(c.id, vCard);
    remote.push({ key: c.id, stamp: hash });
  }
  const local = (await addressBook.listContacts(targetID)).map((node) => {
    const s = readCardStamps(node.vCard ?? "");
    return { localId: node.id, key: s.id, stamp: s.hash };
  });

  const plan = planMirror(remote, local, { complete });
  const itemsTotal = plan.create.length + plan.update.length + plan.remove.length;
  let itemsDone = 0;
  const step = () => {
    itemsDone++;
    if (itemsDone % 10 === 0 || itemsDone === itemsTotal) {
      provider.reportProgress({ accountId, folderId, itemsDone, itemsTotal });
    }
  };

  provider.reportSyncState({ accountId, folderId, syncState: "sync" });
  let failed = 0;
  for (const key of plan.create) {
    throwIfCancelled();
    await addressBook.createContact(targetID, cards.get(key)).catch(() => failed++);
    step();
  }
  for (const { key, localId } of plan.update) {
    throwIfCancelled();
    await addressBook.updateContact(localId, cards.get(key)).catch(() => failed++);
    step();
  }
  for (const localId of plan.remove) {
    throwIfCancelled();
    await addressBook.deleteContact(localId).catch(() => failed++);
    step();
  }

  const summary =
    `${remote.length} contacts: +${plan.create.length} ` +
    `~${plan.update.length} -${plan.remove.length}`;
  provider.reportEventLog({ level: "info", accountId, folderId, message: `[contacts] ${summary}` });
  if (failed) return warning(`${failed} contact(s) could not be written`, summary);
  if (!complete) {
    return warning("The Contacts folder is larger than this provider reads; nothing was removed", summary);
  }
  return ok(summary);
}
