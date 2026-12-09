// End-to-end smoke test: load the background page against stubbed
// WebExtension APIs, play TbSync's side of the port, and run a setup and
// a sync of both folders against a fake Outlook on the web. No Thunderbird.
import assert from "node:assert/strict";

const SRC = new URL("../../src", import.meta.url).href;
const listeners = {};
const on = (name) => ({
  addListener: (fn) => ((listeners[name] ??= []).push(fn)),
  removeListener: (fn) => (listeners[name] = (listeners[name] ?? []).filter((f) => f !== fn)),
});

const store = {};
const books = new Map(); // id → Map(contactId → vCard)
const calendars = new Map(); // id → {props, items: Map}
let nextId = 1;
const tabs = [];
const b64url = (o) => Buffer.from(JSON.stringify(o)).toString("base64url");
const token = (exp) =>
  `Bearer ${b64url({})}.${b64url({ tid: "T1", oid: "O1", upn: "jane@contoso.com", aud: "https://outlook.office.com", exp })}.s`;

const api = {
  runtime: {
    id: "owa4tbsync@bulbashenko.dev",
    getManifest: () => ({ name: "OWA-4-TbSync", version: "0.1.0", icons: {} }),
    getURL: (p) => `moz-extension://x/${p}`,
    sendMessage: async (...a) => {
      if (typeof a[0] === "string") return { ok: true }; // announce to TbSync
      for (const fn of listeners["runtime.onMessage"] ?? []) {
        const r = fn(a[0], {});
        if (r) return r;
      }
    },
    onMessage: on("runtime.onMessage"),
    onMessageExternal: on("runtime.onMessageExternal"),
    onConnectExternal: on("runtime.onConnectExternal"),
  },
  storage: {
    local: {
      get: async (k) => (k in store ? { [k]: structuredClone(store[k]) } : {}),
      set: async (o) => Object.assign(store, structuredClone(o)),
    },
  },
  webRequest: { onSendHeaders: on("webRequest.onSendHeaders") },
  tabs: {
    create: async ({ url, active, windowId }) => {
      const id = nextId++;
      tabs.push({ id, url, active, windowId });
      // The Outlook page starts making requests with its token shortly after.
      setTimeout(() => {
        for (const fn of listeners["webRequest.onSendHeaders"] ?? []) {
          fn({
            url: "https://outlook.office.com/owa/service.svc?action=GetFolder",
            tabId: id,
            originUrl: "https://outlook.office.com/mail/",
            requestHeaders: [
              { name: "Authorization", value: token(Math.floor(Date.now() / 1000) + 3600) },
              { name: "X-AnchorMailbox", value: "OID:O1@T1" },
            ],
          });
        }
      }, 10);
      return { id };
    },
    remove: async () => {},
    onRemoved: on("tabs.onRemoved"),
  },
  windows: {
    create: async () => ({ id: nextId++ }),
    getAll: async () => [{ id: 1, focused: true, type: "normal" }],
    update: async () => {},
    onRemoved: on("windows.onRemoved"),
  },
  addressBooks: {
    create: async ({ name }) => {
      const id = `ab${nextId++}`;
      books.set(id, new Map());
      return id;
    },
    get: async (id) => (books.has(id) ? { id } : null),
    delete: async (id) => books.delete(id),
    provider: { onSearchRequest: on("addressBooks.provider.onSearchRequest") },
  },
  contacts: {
    list: async (book) => [...(books.get(book) ?? [])].map(([id, vCard]) => ({ id, properties: { vCard } })),
    create: async (book, { vCard }) => {
      const id = `c${nextId++}`;
      books.get(book).set(id, vCard);
      return id;
    },
    update: async (id, { vCard }) => {
      for (const b of books.values()) if (b.has(id)) b.set(id, vCard);
    },
    delete: async (id) => {
      for (const b of books.values()) b.delete(id);
    },
  },
  calendar: {
    provider: { onSync: on("cal.onSync"), onResetSync: on("cal.onResetSync") },
    calendars: {
      create: async (props) => {
        const id = `cal${nextId++}`;
        calendars.set(id, { props, items: new Map() });
        return { id };
      },
      get: async (id) => (calendars.has(id) ? { id, ...calendars.get(id).props } : null),
      query: async () => [...calendars.values()].map((c) => c.props),
      update: async (id, p) => Object.assign(calendars.get(id).props, p),
      remove: async (id) => calendars.delete(id),
    },
    items: {
      query: async ({ calendarId }) => {
        const c = calendars.get(calendarId.replace(/#cache$/, ""));
        return [...c.items].map(([id, item]) => ({ id, type: "event", item }));
      },
      create: async (calendarId, { id, item }) => {
        calendars.get(calendarId.replace(/#cache$/, "")).items.set(id, item);
        return { id, type: "event", item };
      },
      remove: async (calendarId, id) => calendars.get(calendarId.replace(/#cache$/, "")).items.delete(id),
    },
  },
};
globalThis.browser = api;
globalThis.messenger = api;

// Fake Outlook on the web.
let people = [
  { PersonaId: { Id: "P1" }, DisplayName: "Bob One", EmailAddresses: [{ EmailAddress: "bob@x.org" }] },
  { PersonaId: { Id: "P2" }, DisplayName: "Ann Two", EmailAddresses: [{ EmailAddress: "ann@x.org" }] },
];
let events = [
  { ItemId: { Id: "E1", ChangeKey: "k1" }, Subject: "Standup", Start: "2026-12-10T09:00:00Z", End: "2026-12-10T09:15:00Z" },
];
const calls = [];
globalThis.fetch = async (url, init) => {
  const action = new URL(url).searchParams.get("action");
  calls.push({ action, auth: init.headers.Authorization, anchor: init.headers["X-AnchorMailbox"] });
  let body;
  if (action === "FindPeople") {
    const req = JSON.parse(init.body).Body;
    const folder = req.ParentFolderId.BaseFolderId.Id;
    body = { Body: { ResponseClass: "Success", ResultSet: folder === "contacts" ? people : people.slice(0, 1) } };
  } else if (action === "FindItem") {
    body = { Body: { ResponseMessages: { Items: [{ ResponseClass: "Success", RootFolder: { Items: events, IncludesLastItemInRange: true } }] } } };
  } else throw new Error("unexpected " + action);
  return { status: 200, ok: true, text: async () => JSON.stringify(body) };
};

await import(`${SRC}/background.mjs`);

// ── Play TbSync: open the port, answer provider→host commands. ───────────
const accounts = new Map();
const hostPort = {
  name: "tbsync-v5",
  sender: { id: "tbsync@jobisoft.de" },
  _listeners: [],
  onMessage: { addListener: (fn) => hostPort._listeners.push(fn) },
  onDisconnect: { addListener: () => {} },
  disconnect() {},
  posted: [],
  postMessage(msg) {
    hostPort.posted.push(msg);
    if (msg.cmd) setTimeout(() => answerProvider(msg), 0);
    else if (msg.requestId) pending.get(msg.requestId)?.(msg);
  },
};
const pending = new Map();
let rid = 0;
function hostCall(cmd, args) {
  const requestId = `h${++rid}`;
  return new Promise((resolve) => {
    pending.set(requestId, resolve);
    for (const fn of hostPort._listeners) fn({ requestId, cmd, args });
  });
}
function reply(requestId, result) {
  for (const fn of hostPort._listeners) fn({ requestId, ok: true, result });
}
function answerProvider({ requestId, cmd, args }) {
  switch (cmd) {
    case "registerAccount": {
      const accountId = `acc${accounts.size + 1}`;
      accounts.set(accountId, {
        account: { accountId, accountName: args.accountName, enabled: false, custom: args.custom },
        folders: args.initialFolders.map((f) => ({ ...f, accountId, sessionId: "s1", custom: {} })),
      });
      return reply(requestId, { accountId });
    }
    case "getAccount":
      return reply(requestId, structuredClone(accounts.get(args.accountId)));
    case "listAccounts":
      return reply(requestId, [...accounts.values()].map((a) => structuredClone(a.account)));
    case "updateFolder": {
      const f = accounts.get(args.accountId).folders.find((x) => x.folderId === args.folderId);
      const { custom, ...top } = args.patch;
      Object.assign(f, top);
      if (custom) Object.assign(f.custom, custom);
      return reply(requestId, null);
    }
    case "updateAccount": {
      const a = accounts.get(args.accountId).account;
      const { custom, ...top } = args.patch;
      Object.assign(a, top);
      if (custom) Object.assign(a.custom, custom);
      return reply(requestId, null);
    }
    case "pushFolderList":
    case "setAccountSetupLock":
      return reply(requestId, null);
    default:
      return reply(requestId, null);
  }
}
for (const fn of listeners["runtime.onConnectExternal"]) fn(hostPort);
await new Promise((r) => setTimeout(r, 20));

// ── Setup ────────────────────────────────────────────────────────────────
const setupDone = hostCall("openSetupPopup", { setupToken: "tok1" });
await new Promise((r) => setTimeout(r, 20));
const setupReply = await api.runtime.sendMessage({ type: "owa.setup", owaUrl: "https://outlook.office.com", accountName: "" });
assert.equal(setupReply.ok, true, JSON.stringify(setupReply));
assert.equal(setupReply.result.accountName, "jane@contoso.com");
assert.equal(setupReply.result.custom.user, "t1/o1");
assert.equal(tabs[0].windowId, 1, "sign-in tab opens in a normal window");
assert.equal(tabs[0].active, true);
for (const fn of listeners["runtime.onMessage"]) {
  fn({ type: "tbsync-setup-completed", setupToken: "tok1", ...setupReply.result }, {});
}
const setup = await setupDone;
assert.equal(setup.ok, true, JSON.stringify(setup));
const accountId = setup.result.accountId;
console.log("setup ok:", accountId, accounts.get(accountId).account.custom.email);

// A second setup for the same person is refused.
const dup = await api.runtime.sendMessage({ type: "owa.setup", owaUrl: "https://outlook.office.com" });
assert.equal(dup.ok, false);
console.log("duplicate refused:", dup.error);

// ── Enable + sync ────────────────────────────────────────────────────────
accounts.get(accountId).account.enabled = true;
assert.equal((await hostCall("accountEnabled", { accountId })).ok, true);
assert.equal(listeners["addressBooks.provider.onSearchRequest"].length, 1, "GAL registered");

assert.equal((await hostCall("syncAccount", { accountId })).ok, true);
const [contactsF, calendarF] = accounts.get(accountId).folders;
let r = await hostCall("syncFolder", { accountId, folderId: contactsF.folderId });
assert.equal(r.ok, true, JSON.stringify(r));
console.log("contacts:", r.result.message);
r = await hostCall("syncFolder", { accountId, folderId: calendarF.folderId });
assert.equal(r.ok, true, JSON.stringify(r));
console.log("calendar:", r.result.message);
const book = books.get(accounts.get(accountId).folders[0].targetID);
assert.equal(book.size, 2);
const cal = calendars.get(accounts.get(accountId).folders[1].targetID);
assert.equal(cal.items.size, 1);
assert.equal(cal.props.readOnly, true);
assert.equal(cal.props.type, "ext-owa4tbsync@bulbashenko.dev");

// Second sync with one change, one removal, one addition.
people = [{ ...people[0], DisplayName: "Bob Renamed" }, { PersonaId: { Id: "P3" }, DisplayName: "Cy Three" }];
events = [{ ...events[0], ItemId: { Id: "E1", ChangeKey: "k2" } }, { ItemId: { Id: "E2", ChangeKey: "a" }, Subject: "1:1", Start: "2026-12-11T10:00:00Z", End: "2026-12-11T10:30:00Z" }];
r = await hostCall("syncFolder", { accountId, folderId: contactsF.folderId });
console.log("contacts (2nd):", r.result.message);
assert.match(r.result.message, /\+1 ~1 -1/);
r = await hostCall("syncFolder", { accountId, folderId: calendarF.folderId });
console.log("calendar (2nd):", r.result.message);
assert.match(r.result.message, /\+1 ~1 -0/);
r = await hostCall("syncFolder", { accountId, folderId: calendarF.folderId });
assert.match(r.result.message, /\+0 ~0 -0/);
console.log("calendar (3rd, unchanged):", r.result.message);

// ── GAL search ───────────────────────────────────────────────────────────
const gal = await listeners["addressBooks.provider.onSearchRequest"][0]({}, "bo");
assert.equal(gal.results[0].DisplayName, "Bob Renamed");
assert.equal(gal.results[0].id, undefined);
console.log("gal:", gal);

// Our own fetches used the captured token and anchor.
assert.ok(calls.every((c) => c.auth.startsWith("Bearer ") && c.anchor === "OID:O1@T1"));

// ── Calendar Reload → TbSync requestSync ─────────────────────────────────
hostPort.posted.length = 0;
listeners["cal.onSync"][0]({ id: accounts.get(accountId).folders[1].targetID, name: "x" });
await new Promise((r) => setTimeout(r, 10));
assert.ok(hostPort.posted.some((m) => m.cmd === "requestSync"));

// ── Renaming the directory replaces it ───────────────────────────────────
const saved = await api.runtime.sendMessage({ type: "owa.saveAccount", accountId, patch: { galName: "Contoso" } });
assert.equal(saved.ok, true, JSON.stringify(saved));
assert.equal(saved.result.galName, "Contoso");
assert.equal(listeners["addressBooks.provider.onSearchRequest"].length, 1);
console.log("gal renamed:", saved.result.galName);

// ── Disconnect removes the directory ─────────────────────────────────────
await hostCall("accountDisabled", { accountId });
assert.equal(listeners["addressBooks.provider.onSearchRequest"].length, 0);
console.log("ALL SMOKE CHECKS PASSED");
process.exit(0);
