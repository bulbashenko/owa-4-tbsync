/**
 * One call to Outlook on the web's own JSON API, `/owa/service.svc`.
 *
 * This is the endpoint the Outlook page itself talks to. It speaks EWS
 * operations (FindPeople, FindItem, GetItem, …) as JSON, and accepts the
 * first-party token captured in `tokens.mjs`.
 */

import { ERR, withCode } from "../../vendor/tbsync/provider.mjs";
import { authExpired, freshToken, silentRefresh } from "./tokens.mjs";

/** Set by the provider so a cancel can abort a request in flight. */
let signalFor = () => null;
export function setSyncSignalResolver(fn) {
  signalFor = fn;
}

async function post(token, action, body, signal) {
  try {
    return await fetch(
      `${token.owaUrl}/owa/service.svc?action=${encodeURIComponent(action)}`,
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json; charset=utf-8",
          Accept: "application/json",
          Authorization: token.auth,
          Action: action,
          "X-AnchorMailbox": token.anchor ?? "",
          "X-RoutingParameter-SessionKey": token.anchor ?? "",
          "X-Requested-With": "XMLHttpRequest",
        },
        body: JSON.stringify(body),
        credentials: "omit",
        signal,
      },
    );
  } catch (err) {
    if (err?.name === "AbortError") throw err;
    throw withCode(new Error(`Outlook on the web is unreachable: ${err?.message ?? err}`), ERR.NETWORK);
  }
}

/** 440 is Outlook on the web's "login timeout". */
const isAuthStatus = (s) => s === 401 || s === 440;

/**
 * POST one action with the account owner's token. On an auth failure the
 * token is refreshed once (unattended) and the call retried.
 *
 * @param {{user: string, accountId?: string, action: string, body: object,
 *   allowSilent?: boolean}} args  `allowSilent: false` never opens a refresh
 *   tab - for calls made while the user is typing.
 * @returns {Promise<object>} the parsed JSON answer
 */
export async function owaCall({ user, accountId, action, body, allowSilent = true }) {
  if (!user) throw withCode(new Error("This account has no Outlook sign-in."), ERR.AUTH);
  const signal = accountId ? signalFor(accountId) : null;

  let token = await freshToken(user, { allowSilent });
  let resp = await post(token, action, body, signal);
  if (isAuthStatus(resp.status)) {
    if (!allowSilent) throw authExpired();
    token = await silentRefresh(user, { notAuth: token.auth });
    if (!token) throw authExpired();
    resp = await post(token, action, body, signal);
    if (isAuthStatus(resp.status)) throw authExpired();
  }

  const text = await resp.text();
  if (resp.status === 429 || resp.status === 503) {
    throw withCode(new Error(`Outlook on the web is throttling requests (HTTP ${resp.status}).`), ERR.NETWORK);
  }
  if (!resp.ok) {
    const err = withCode(
      new Error(`Outlook on the web ${action}: HTTP ${resp.status} ${text.slice(0, 200)}`),
      ERR.NETWORK,
    );
    err.status = resp.status;
    throw err;
  }
  try {
    return JSON.parse(text);
  } catch {
    // An HTML page instead of JSON: usually a sign-in page, i.e. the session
    // behind the token is gone.
    throw authExpired();
  }
}

/** The first response message of an EWS-style answer, or throw its error. */
export function firstResponse(json, action) {
  const msg = json?.Body?.ResponseMessages?.Items?.[0];
  if (!msg) throw new Error(`Outlook on the web ${action} returned no response message.`);
  if (msg.ResponseClass && msg.ResponseClass !== "Success") {
    throw new Error(
      `Outlook on the web ${action}: ${msg.ResponseCode || msg.ResponseClass} ${msg.MessageText || ""}`.trim(),
    );
  }
  return msg;
}
