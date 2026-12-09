import { test } from "node:test";
import assert from "node:assert/strict";
import {
  contactToVCard,
  personaEmails,
  personaToContact,
  readCardStamps,
  toSearchResult,
} from "../../src/modules/codec/contact.mjs";

const persona = {
  PersonaId: { Id: "AAQkADk=" },
  DisplayName: "Doe, Jane",
  GivenName: "Jane",
  Surname: "Doe",
  Title: "Engineer",
  CompanyName: "Contoso; Ltd",
  Departments: ["R&D"],
  EmailAddresses: [
    { EmailAddress: "/o=ExchangeLabs/ou=Exchange/cn=Recipients/cn=jane", OriginalDisplayName: "jane@contoso.com" },
    { EmailAddress: "JANE@contoso.com" },
    { EmailAddress: "jane.doe@contoso.com" },
  ],
  BusinessPhoneNumbers: [{ Value: { Number: "+31 20 123" } }],
  MobilePhones: [{ Number: "+31 6 999" }],
};

test("LegacyExchangeDN entries resolve to SMTP, duplicates are dropped", () => {
  assert.deepEqual(personaEmails(persona), ["jane@contoso.com", "jane.doe@contoso.com"]);
});

test("a SIP address is the last resort", () => {
  assert.deepEqual(personaEmails({ ImAddress: "sip:bob@contoso.com" }), ["bob@contoso.com"]);
});

test("persona maps to flat fields with its id", () => {
  const c = personaToContact(persona);
  assert.equal(c.id, "AAQkADk=");
  assert.equal(c.PrimaryEmail, "jane@contoso.com");
  assert.equal(c.SecondEmail, "jane.doe@contoso.com");
  assert.equal(c.Department, "R&D");
  assert.equal(c.WorkPhone, "+31 20 123");
  assert.equal(c.CellularNumber, "+31 6 999");
});

test("a persona with no name and no address is dropped", () => {
  assert.equal(personaToContact({}), null);
});

test("a persona without an id is keyed by its address", () => {
  const c = personaToContact({ DisplayName: "Bob", EmailAddress: { EmailAddress: "Bob@x.org" } });
  assert.equal(c.id, "smtp:bob@x.org");
});

test("search results carry no internal id", () => {
  const r = toSearchResult(personaToContact(persona));
  assert.equal(r.id, undefined);
  assert.equal(r.DisplayName, "Doe, Jane");
});

test("vCard stamps round-trip and the hash follows the content", async () => {
  const c = personaToContact(persona);
  const { vCard, hash } = await contactToVCard(c);
  assert.match(vCard, /^ORG:Contoso\\; Ltd;R&D$/m);
  assert.match(vCard, /^FN:Doe\\, Jane$/m);
  assert.deepEqual(readCardStamps(vCard), { id: "AAQkADk=", hash });

  const again = await contactToVCard({ ...c });
  assert.equal(again.hash, hash);
  const changed = await contactToVCard({ ...c, JobTitle: "Manager" });
  assert.notEqual(changed.hash, hash);
});

test("stamps are found whatever case or group Thunderbird writes back", () => {
  const card = "BEGIN:VCARD\r\nitem1.x-owa-id:abc\\,def\r\nX-OWA-HASH:00ff\r\nEND:VCARD";
  assert.deepEqual(readCardStamps(card), { id: "abc,def", hash: "00ff" });
  assert.deepEqual(readCardStamps("BEGIN:VCARD\r\nFN:x\r\nEND:VCARD"), { id: null, hash: null });
});
