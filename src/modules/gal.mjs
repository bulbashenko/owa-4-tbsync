/**
 * The organisation's Global Address List, searched live.
 *
 * One read-only directory per connected account, named after the
 * organisation (the domain of the signed-in address, renamable in the
 * account settings). It holds nothing: Thunderbird asks
 * `addressBooks.provider.onSearchRequest` as the user types, and the answer
 * comes from Outlook on the web's FindPeople over the directory.
 *
 * This is not a TbSync folder. A directory of tens of thousands of people is
 * searched, never synced, so it lives beside the account rather than in its
 * folder list - the same choice EAS-4-TbSync makes for its GAL.
 */

import { ERR } from "../vendor/tbsync/provider.mjs";
import { toSearchResult } from "./codec/contact.mjs";
import { domainOf } from "./owa/jwt.mjs";
import { searchDirectory } from "./owa/people.mjs";

const MIN_QUERY_LENGTH = 2;

/** accountId → { callback, addressBookId, name, user } */
const listeners = new Map();

export const galBookId = (accountId) => `owa-gal-${accountId}`;

/** The directory's name: the user's choice, else the organisation's domain. */
export function galName(account) {
  const custom = account?.custom ?? {};
  return (
    (typeof custom.galName === "string" && custom.galName.trim()) ||
    domainOf(custom.email) ||
    account?.accountName ||
    "Directory"
  );
}

export const galEnabled = (account) => account?.custom?.gal !== false;

function removeListener(entry) {
  try {
    messenger.addressBooks.provider.onSearchRequest.removeListener(entry.callback);
  } catch {
    /* already gone */
  }
}

/**
 * Make an account's directory match its row: present (under its current name)
 * when the account is connected and the directory is wanted, absent otherwise.
 * Idempotent.
 */
export async function reconcileGal(provider, account) {
  const accountId = account?.accountId;
  if (!accountId) return;
  const want =
    account.enabled !== false && galEnabled(account) && !!account.custom?.user;
  if (!want) {
    await disableGal(accountId);
    return;
  }

  const name = galName(account);
  const user = account.custom.user;
  const existing = listeners.get(accountId);
  if (existing && existing.name === name && existing.user === user) return;
  // A new name means a new directory: drop the old one first, or the
  // listener would be registered again under an id that already exists.
  if (existing) await disableGal(accountId);

  const addressBookId = galBookId(accountId);
  const callback = async (_node, searchString) => {
    const query = String(searchString ?? "").trim();
    // Incomplete, so Thunderbird asks again on the next keystroke instead of
    // narrowing an empty answer locally.
    if (query.length < MIN_QUERY_LENGTH) return { results: [], isCompleteResult: false };
    try {
      const { contacts, complete } = await searchDirectory({ user, query, allowSilent: true });
      return { results: contacts.map(toSearchResult), isCompleteResult: complete };
    } catch (err) {
      provider.reportEventLog({
        level: err?.code === ERR.AUTH ? "info" : "warning",
        accountId,
        message: `[gal] search failed: ${err?.message ?? String(err)}`,
      });
      // A failed search says nothing about the match set; calling it final
      // would silence the directory for the rest of the typing.
      return { results: [], isCompleteResult: false };
    }
  };

  try {
    messenger.addressBooks.provider.onSearchRequest.addListener(callback, {
      addressBookName: name,
      id: addressBookId,
      isSecure: true,
    });
  } catch (err) {
    provider.reportEventLog({
      level: "warning",
      accountId,
      message: `[gal] could not register the directory: ${err?.message ?? String(err)}`,
    });
    return;
  }
  listeners.set(accountId, { callback, addressBookId, name, user });
}

/** Stop answering searches for an account and drop its directory. */
export async function disableGal(accountId) {
  const entry = listeners.get(accountId);
  if (!entry) return;
  listeners.delete(accountId);
  removeListener(entry);
  try {
    await messenger.addressBooks.delete(entry.addressBookId);
  } catch {
    // Some versions refuse to delete a provider directory; with no listener
    // behind it, it simply finds nothing.
  }
}

/** Bring every account's directory in line - at each connect to the host. */
export async function reconcileAllGal(provider) {
  let accounts;
  try {
    accounts = await provider.listAccounts();
  } catch {
    return;
  }
  for (const account of accounts ?? []) await reconcileGal(provider, account);
}
