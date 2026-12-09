/**
 * People: the organisation's directory (GAL) and the user's own contacts,
 * both through FindPeople - the call Outlook on the web's people picker uses.
 */

import { personaToContact } from "../codec/contact.mjs";
import { owaCall } from "./service.mjs";

export const PAGE_SIZE = 100;
/** Safety stop for a personal contacts folder; far beyond any real one. */
const MAX_CONTACTS = 20_000;

/** @param {"directory"|"contacts"} folderId  GAL, or the user's Contacts */
function findPeopleBody(query, offset, max, folderId) {
  return {
    __type: "FindPeopleJsonRequest:#Exchange",
    Header: {
      __type: "JsonRequestHeaders:#Exchange",
      RequestServerVersion: "Exchange2013",
    },
    Body: {
      __type: "FindPeopleRequest:#Exchange",
      IndexedPageItemView: {
        __type: "IndexedPageView:#Exchange",
        BasePoint: "Beginning",
        Offset: offset,
        MaxEntriesReturned: max,
      },
      QueryString: query || null,
      SearchPeopleSuggestionIndex: false,
      ParentFolderId: {
        __type: "TargetFolderId:#Exchange",
        BaseFolderId: { __type: "DistinguishedFolderId:#Exchange", Id: folderId },
      },
      PersonaShape: { __type: "PersonaResponseShape:#Exchange", BaseShape: "Default" },
    },
  };
}

function personasOf(json) {
  const body = json?.Body ?? json;
  if (body?.ResponseClass && body.ResponseClass !== "Success") {
    throw new Error(
      `Outlook on the web FindPeople: ${body.ResponseCode || body.ResponseClass} ${body.MessageText || ""}`.trim(),
    );
  }
  const list = body?.ResultSet ?? json?.ResultSet ?? json?.value ?? [];
  return Array.isArray(list) ? list : [];
}

/**
 * Search the directory. `complete` is false when the server may hold more
 * matches than it sent - Thunderbird then keeps asking as the user types,
 * instead of narrowing a partial answer locally.
 */
export async function searchDirectory({ user, query, allowSilent = false }) {
  const json = await owaCall({
    user,
    action: "FindPeople",
    body: findPeopleBody(query, 0, PAGE_SIZE, "directory"),
    allowSilent,
  });
  const personas = personasOf(json);
  const contacts = personas.map(personaToContact).filter(Boolean);
  return { contacts, complete: personas.length < PAGE_SIZE };
}

/**
 * Every contact in the user's own Contacts folder, paged.
 * @returns {Promise<{contacts: ReturnType<typeof personaToContact>[], complete: boolean}>}
 */
export async function fetchPersonalContacts({ user, accountId, throwIfCancelled }) {
  const contacts = [];
  for (let offset = 0; offset < MAX_CONTACTS; offset += PAGE_SIZE) {
    throwIfCancelled?.();
    const json = await owaCall({
      user,
      accountId,
      action: "FindPeople",
      body: findPeopleBody("", offset, PAGE_SIZE, "contacts"),
    });
    const personas = personasOf(json);
    for (const p of personas) {
      const c = personaToContact(p);
      if (c) contacts.push(c);
    }
    if (personas.length < PAGE_SIZE) return { contacts, complete: true };
  }
  return { contacts, complete: false };
}
