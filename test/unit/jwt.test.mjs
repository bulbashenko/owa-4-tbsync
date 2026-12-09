import { test } from "node:test";
import assert from "node:assert/strict";
import {
  domainOf,
  isOutlookAudience,
  msLeft,
  parseJwt,
  tokenIdentity,
} from "../../src/modules/owa/jwt.mjs";

function b64url(obj) {
  return Buffer.from(JSON.stringify(obj)).toString("base64url");
}
function fakeToken(payload) {
  return `Bearer ${b64url({ alg: "none" })}.${b64url(payload)}.sig`;
}

test("identity comes from tid/oid, lower-cased, with the upn as email", () => {
  const auth = fakeToken({
    tid: "AAAA-tenant",
    oid: "BBBB-user",
    upn: "Jane.Doe@Contoso.com",
    exp: 2_000_000_000,
    aud: "https://outlook.office.com",
  });
  const id = tokenIdentity(auth);
  assert.equal(id.user, "aaaa-tenant/bbbb-user");
  assert.equal(id.tenant, "aaaa-tenant");
  assert.equal(id.email, "jane.doe@contoso.com");
  assert.equal(id.exp, 2_000_000_000_000);
  assert.equal(id.aud, "https://outlook.office.com");
});

test("a non-email upn is skipped for the next address-shaped claim", () => {
  const id = tokenIdentity(
    fakeToken({ tid: "t", oid: "o", upn: "live.com#x", preferred_username: "x@y.org" }),
  );
  assert.equal(id.email, "x@y.org");
});

test("payloads with UTF-8 names decode", () => {
  const p = parseJwt(fakeToken({ name: "Jürgen Ødegård" }));
  assert.equal(p.name, "Jürgen Ødegård");
});

test("garbage is not a token", () => {
  assert.equal(parseJwt("Bearer nope"), null);
  assert.equal(parseJwt(undefined), null);
  assert.equal(tokenIdentity("Bearer x.y.z").user, null);
});

test("audience filter keeps Exchange Online and unknown, drops other services", () => {
  assert.ok(isOutlookAudience("https://outlook.office.com"));
  assert.ok(isOutlookAudience("https://outlook.office365.com/"));
  assert.ok(isOutlookAudience("https://outlook.cloud.microsoft"));
  assert.ok(isOutlookAudience("00000002-0000-0ff1-ce00-000000000000"));
  assert.ok(isOutlookAudience(null));
  assert.ok(!isOutlookAudience("https://graph.microsoft.com"));
  assert.ok(!isOutlookAudience("https://substrate.office.com"));
  assert.ok(!isOutlookAudience("https://outlook.office.com/search"));
  assert.ok(!isOutlookAudience("https://evil.example/outlook.office.com"));
  assert.ok(!isOutlookAudience("not a url"));
});

test("msLeft", () => {
  assert.equal(msLeft({ auth: "x", exp: 10_000 }, 4_000), 6_000);
  assert.equal(msLeft(null, 0), -Infinity);
  assert.equal(msLeft({ auth: "Bearer junk" }, 0), -Infinity);
});

test("domainOf", () => {
  assert.equal(domainOf("jane@Contoso.COM"), "contoso.com");
  assert.equal(domainOf(""), "");
  assert.equal(domainOf(undefined), "");
});
