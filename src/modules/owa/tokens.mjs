/**
 * The Outlook on the web token, observed rather than minted.
 *
 * Outlook on the web authenticates its own API with a Bearer token issued to
 * Microsoft's first-party "One Outlook Web" client. That client is already
 * consented in every Microsoft 365 tenant and passes Conditional Access
 * policies that block third-party apps, ActiveSync and EWS OAuth - which is
 * the whole reason this provider exists. We cannot ask for such a token
 * ourselves, so we watch the requests of an Outlook tab the user signed in to
 * and reuse the token it sends:
 *
 *   1. the user signs in to Outlook on the web in a normal Thunderbird tab;
 *   2. `webRequest.onSendHeaders` sees the page's `Authorization` header;
 *   3. the token is filed under its owner ("<tenant>/<object id>" from the
 *      JWT), and every account of that owner uses it.
 *
 * Tokens live in this add-on's own `storage.local`, never in the TbSync
 * account row: they change every hour, and the row is the host's. The row
 * only names whose token to use (`custom.user`).
 *
 * Refreshing is the same trick, unattended: open the mailbox in a background
 * tab, wait for its first request, close the tab. It works for as long as the
 * Microsoft sign-in session in Thunderbird's cookie jar does.
 */

import { ERR, withCode } from "../../vendor/tbsync/provider.mjs";
import { isOutlookAudience, msLeft, tokenIdentity } from "./jwt.mjs";

export const OWA_ORIGINS = [
  "https://outlook.office.com",
  "https://outlook.office365.com",
  "https://outlook.cloud.microsoft",
];
export const DEFAULT_OWA_URL = OWA_ORIGINS[0];

const STORAGE_KEY = "owa.tokens";

/** A token with less life than this is refreshed before use. */
const MIN_LIFE_MS = 5 * 60_000;
/** How long an interactive sign-in may take. */
const SIGN_IN_TIMEOUT_MS = 5 * 60_000;
/** How long an unattended refresh waits for the background tab. */
const SILENT_TIMEOUT_MS = 45_000;

/** user → { auth, anchor, exp, email, tenant, owaUrl, ts } */
let tokens = null;
/** user → epoch ms the current token was last seen on the wire (memory only). */
const lastSeen = new Map();
/** Pending waits for a token: { match(user, record), resolve }. */
const waiters = new Set();
/** user → in-flight silent refresh, so concurrent callers share one tab. */
const refreshing = new Map();

async function load() {
  if (!tokens) {
    const rv = await browser.storage.local.get(STORAGE_KEY);
    tokens = rv[STORAGE_KEY] ?? {};
  }
  return tokens;
}

async function persist() {
  await browser.storage.local.set({ [STORAGE_KEY]: tokens });
}

function originOf(url) {
  try {
    return new URL(url).origin;
  } catch {
    return null;
  }
}

/** The token currently held for a user, or null. */
export async function getToken(user) {
  if (!user) return null;
  return (await load())[user] ?? null;
}

/** Forget a user's token (no account uses it any more). */
export async function forgetToken(user) {
  if (!user) return;
  const all = await load();
  if (!(user in all)) return;
  delete all[user];
  lastSeen.delete(user);
  await persist();
}

/**
 * File one observed `Authorization` header. Returns the owner and record, or
 * null when the header is not an Outlook on the web token.
 */
export async function captureAuthHeader({ auth, anchor, url }) {
  if (typeof auth !== "string" || !auth.startsWith("Bearer ")) return null;
  const id = tokenIdentity(auth);
  if (!id.user || !isOutlookAudience(id.aud)) return null;

  const all = await load();
  const prev = all[id.user];
  const now = Date.now();
  let record = prev;

  if (prev?.auth !== auth) {
    // A page can still send an older token for a while after it has a newer
    // one. Never swap a token for one that dies sooner.
    if (prev?.exp && id.exp && id.exp < prev.exp && msLeft(prev, now) > 0) {
      return null;
    }
    const origin = originOf(url);
    record = {
      auth,
      anchor: anchor || prev?.anchor || id.email || null,
      exp: id.exp,
      email: id.email || prev?.email || "",
      tenant: id.tenant,
      owaUrl: OWA_ORIGINS.includes(origin)
        ? origin
        : (prev?.owaUrl ?? DEFAULT_OWA_URL),
      ts: now,
    };
    all[id.user] = record;
    await persist();
  }

  // Waiters are told about every sighting, not only new tokens: a tab opened
  // to sign in often replays the token we already hold, and that still
  // answers "is this user signed in?".
  lastSeen.set(id.user, now);
  for (const w of [...waiters]) {
    if (w.match(id.user, record, now)) w.resolve({ user: id.user, ...record });
  }
  return { user: id.user, record };
}

/**
 * Watch Outlook on the web's requests for tokens. Call once, at the top level
 * of the background page.
 */
export function installTokenCapture() {
  browser.webRequest.onSendHeaders.addListener(
    (details) => {
      // Our own calls carry a token we already hold. Seeing it again would
      // satisfy a refresh that is waiting for a *new* one.
      const from = details.originUrl ?? details.documentUrl ?? "";
      if (from.startsWith("moz-extension:")) return;
      let auth = null;
      let anchor = null;
      for (const h of details.requestHeaders ?? []) {
        const n = h.name.toLowerCase();
        if (n === "authorization") auth = h.value;
        else if (n === "x-anchormailbox") anchor = h.value;
      }
      if (!auth) return;
      captureAuthHeader({ auth, anchor, url: details.url }).catch((err) =>
        console.warn("[owa-4-tbsync] token capture failed:", err),
      );
    },
    { urls: OWA_ORIGINS.map((o) => `${o}/*`) },
    ["requestHeaders"],
  );
}

/**
 * Resolve with the first token sighting `match` accepts. Rejects on timeout,
 * and - when `tabId` is given - as soon as that tab is closed.
 */
function waitForToken(match, { timeoutMs, tabId = null, closedMessage }) {
  return new Promise((resolve, reject) => {
    let timer = null;
    const onRemoved = (closedId) => {
      if (closedId === tabId) {
        settle(() =>
          reject(withCode(new Error(closedMessage), ERR.CANCELLED)),
        );
      }
    };
    const waiter = { match, resolve: (v) => settle(() => resolve(v)) };
    function settle(fn) {
      if (!waiters.has(waiter)) return;
      waiters.delete(waiter);
      clearTimeout(timer);
      if (tabId != null) browser.tabs.onRemoved.removeListener(onRemoved);
      fn();
    }
    waiters.add(waiter);
    timer = setTimeout(
      () =>
        settle(() =>
          reject(
            withCode(
              new Error(
                "No Outlook on the web sign-in was seen. Finish signing in " +
                  "and wait until the mailbox has loaded.",
              ),
              ERR.AUTH,
            ),
          ),
        ),
      timeoutMs,
    );
    if (tabId != null) browser.tabs.onRemoved.addListener(onRemoved);
  });
}

/**
 * Open a tab in a normal Thunderbird window. Without an explicit window the
 * tab goes to the current one, which during setup is our popup - and a popup
 * cannot hold a content tab.
 */
async function openTab(url, { active }) {
  let windowId;
  try {
    const normal = await browser.windows.getAll({ windowTypes: ["normal"] });
    const pick = normal.find((w) => w.focused) ?? normal[normal.length - 1];
    windowId = pick?.id;
    if (active && windowId != null) await browser.windows.update(windowId, { focused: true });
  } catch {
    /* fall back to the platform's choice */
  }
  return browser.tabs.create({ url, active, ...(windowId != null ? { windowId } : {}) });
}

/**
 * Interactive sign-in: open Outlook on the web in a visible tab and resolve
 * with the identity of the first token it uses. The tab is left open - an
 * open Outlook tab keeps its token fresh on its own.
 *
 * @param {{owaUrl?: string, user?: string|null}} [opts]  `user` restricts
 *   the answer to one owner (re-authentication of an existing account).
 * @returns {Promise<{user: string, email: string, tenant: string|null,
 *   anchor: string|null, owaUrl: string}>}
 */
export async function signIn({ owaUrl = DEFAULT_OWA_URL, user = null } = {}) {
  if (!OWA_ORIGINS.includes(owaUrl)) {
    throw new Error(`Not an Outlook on the web address: ${owaUrl}`);
  }
  const since = Date.now();
  const tab = await openTab(`${owaUrl}/mail/`, { active: true });
  const got = await waitForToken(
    (u, rec, seenAt) =>
      (!user || u === user) && seenAt >= since && msLeft(rec, seenAt) > MIN_LIFE_MS,
    {
      timeoutMs: SIGN_IN_TIMEOUT_MS,
      tabId: tab.id,
      closedMessage: "The Outlook tab was closed before sign-in finished.",
    },
  );
  return {
    user: got.user,
    email: got.email,
    tenant: got.tenant,
    anchor: got.anchor,
    owaUrl: got.owaUrl,
  };
}

/**
 * Unattended refresh: load the mailbox in a background tab until it sends a
 * token with enough life left (and, with `notAuth`, a different one), then
 * close the tab. Resolves with the token record, or null when no usable token
 * appeared - the Microsoft session has ended and only an interactive sign-in
 * can help.
 *
 * One refresh per user at a time; concurrent callers share it.
 */
export function silentRefresh(user, { notAuth = null } = {}) {
  if (refreshing.has(user)) return refreshing.get(user);
  const run = (async () => {
    const tok = await getToken(user);
    const owaUrl = tok?.owaUrl ?? DEFAULT_OWA_URL;
    const since = Date.now();
    let tab;
    try {
      tab = await openTab(`${owaUrl}/mail/`, { active: false });
    } catch (err) {
      console.warn("[owa-4-tbsync] could not open a refresh tab:", err);
      return null;
    }
    try {
      const got = await waitForToken(
        (u, rec, seenAt) =>
          u === user &&
          seenAt >= since &&
          rec.auth !== notAuth &&
          msLeft(rec, seenAt) > MIN_LIFE_MS,
        { timeoutMs: SILENT_TIMEOUT_MS, tabId: tab.id, closedMessage: "closed" },
      );
      return await getToken(got.user);
    } catch {
      return null;
    } finally {
      browser.tabs.remove(tab.id).catch(() => {});
    }
  })().finally(() => refreshing.delete(user));
  refreshing.set(user, run);
  return run;
}

/**
 * A token for `user` that will last the next few minutes: the held one when it
 * does, otherwise a silently refreshed one. Throws `E:AUTH` when neither is
 * possible, which TbSync shows as "sign in again".
 */
export async function freshToken(user, { allowSilent = true } = {}) {
  const tok = await getToken(user);
  // A token whose expiry cannot be read is used as is; a 401 settles it.
  if (tok?.auth && tok.exp == null) return tok;
  if (msLeft(tok, Date.now()) > MIN_LIFE_MS) return tok;
  if (allowSilent) {
    const refreshed = await silentRefresh(user);
    if (refreshed) return refreshed;
  }
  throw authExpired();
}

/** Whether a user's token should be renewed ahead of time. */
export async function needsRefresh(user, { withinMs = 2 * 3600_000 } = {}) {
  const tok = await getToken(user);
  if (tok?.auth && tok.exp == null) return false;
  return msLeft(tok, Date.now()) < withinMs;
}

export function authExpired() {
  return withCode(
    new Error(
      "The Outlook on the web sign-in has expired. Use “Sign in again” in " +
        "TbSync, or open Outlook on the web in Thunderbird and sign in.",
    ),
    ERR.AUTH,
  );
}

/** Diagnostics for the config popup - never the token itself. */
export async function tokenStatus(user) {
  const tok = await getToken(user);
  if (!tok) return { hasToken: false };
  const left = msLeft(tok, Date.now());
  return {
    hasToken: true,
    email: tok.email,
    owaUrl: tok.owaUrl,
    capturedAt: tok.ts,
    lastSeenAt: lastSeen.get(user) ?? null,
    expiresInSeconds: Number.isFinite(left) ? Math.round(left / 1000) : null,
  };
}
