/**
 * Reading the first-party Outlook on the web access token.
 *
 * Pure: no `browser.*`, no storage, no clock (callers pass `now`), so it runs
 * under `node --test`.
 *
 * The token is never verified here and does not need to be: it is only ever
 * sent back to the server that issued it. The claims are read for two things
 * - who the token belongs to (the account key) and when it stops working.
 */

/** Decode a JWT access token's payload, or null when it is not one. */
export function parseJwt(authValue) {
  try {
    const jwt = String(authValue ?? "").replace(/^Bearer\s+/i, "");
    const part = jwt.split(".")[1];
    if (!part) return null;
    const b64 = part.replace(/-/g, "+").replace(/_/g, "/");
    const padded = b64 + "=".repeat((4 - (b64.length % 4)) % 4);
    const json = decodeBase64Utf8(padded);
    const payload = JSON.parse(json);
    return payload && typeof payload === "object" ? payload : null;
  } catch {
    return null;
  }
}

function decodeBase64Utf8(b64) {
  const bin = atob(b64);
  const bytes = Uint8Array.from(bin, (c) => c.charCodeAt(0));
  return new TextDecoder().decode(bytes);
}

const isEmail = (s) =>
  typeof s === "string" && /^[^\s@:]+@[^\s@]+\.[^\s@]+$/.test(s);

/**
 * Who a token belongs to.
 *
 * `user` ("<tid>/<oid>", lower case) is the stable account key. The anchor
 * mailbox header alone cannot be: Outlook sends it as "OID:<oid>@<tid>",
 * "PUID:<puid>@<tid>" or an SMTP address for the same mailbox.
 *
 * @returns {{user: string|null, tenant: string|null, email: string, exp: number|null, aud: string|null}}
 */
export function tokenIdentity(authValue) {
  const p = parseJwt(authValue) ?? {};
  const email =
    [p.upn, p.preferred_username, p.email, p.smtp, p.unique_name].find(
      isEmail,
    ) ?? "";
  return {
    user: p.tid && p.oid ? `${p.tid}/${p.oid}`.toLowerCase() : null,
    tenant: p.tid ? String(p.tid).toLowerCase() : null,
    email: email.toLowerCase(),
    exp: typeof p.exp === "number" ? p.exp * 1000 : null,
    aud: typeof p.aud === "string" ? p.aud : null,
  };
}

/**
 * Whether a token is one Outlook on the web's own API accepts.
 *
 * The Outlook page also carries tokens for other Microsoft services. Filing
 * one of those under the account would replace a working token with one the
 * service.svc endpoint rejects, so a token whose audience is known and is not
 * Exchange Online is ignored. A token with no readable audience is kept: it is
 * no worse than not capturing at all, and the first 401 replaces it.
 */
export function isOutlookAudience(aud) {
  if (!aud) return true;
  // Exchange Online's well-known application id.
  if (aud.toLowerCase() === "00000002-0000-0ff1-ce00-000000000000") return true;
  let url;
  try {
    url = new URL(aud);
  } catch {
    return false;
  }
  // The root resource only: the page also sends tokens for sub-resources on
  // the same host (search, for one), which service.svc does not accept.
  return OUTLOOK_HOSTS.has(url.hostname.toLowerCase()) && (url.pathname === "/" || url.pathname === "");
}

const OUTLOOK_HOSTS = new Set([
  "outlook.office.com",
  "outlook.office365.com",
  "outlook.cloud.microsoft",
]);

/** Milliseconds of life left in a token, or -Infinity when unknown/absent. */
export function msLeft(token, now) {
  if (!token?.auth) return -Infinity;
  const exp = token.exp ?? tokenIdentity(token.auth).exp;
  if (exp == null) return -Infinity;
  return exp - now;
}

/** The organisation part of an address: "jane@contoso.com" → "contoso.com". */
export function domainOf(email) {
  const at = String(email ?? "").lastIndexOf("@");
  return at > 0 ? email.slice(at + 1).toLowerCase() : "";
}
