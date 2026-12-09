/**
 * The user's calendar, through Outlook on the web's own API.
 *
 * FindItem with a CalendarView expands recurring series into their individual
 * occurrences for the requested window, so every returned item is a single,
 * concrete event: no recurrence rules to translate.
 */

import { firstResponse, owaCall } from "./service.mjs";

/** Exchange caps a CalendarView; 1000 covers a busy mailbox over ~7 months. */
const MAX_ENTRIES = 1000;

function calendarViewBody(start, end) {
  return {
    __type: "FindItemJsonRequest:#Exchange",
    Header: {
      __type: "JsonRequestHeaders:#Exchange",
      RequestServerVersion: "Exchange2013",
    },
    Body: {
      __type: "FindItemRequest:#Exchange",
      ItemShape: { __type: "ItemResponseShape:#Exchange", BaseShape: "AllProperties" },
      ParentFolderIds: [{ __type: "DistinguishedFolderId:#Exchange", Id: "calendar" }],
      Traversal: "Shallow",
      // The JSON type is the server's class name, CalendarPageView, not the
      // EWS XML element name CalendarView.
      Paging: {
        __type: "CalendarPageView:#Exchange",
        StartDate: start.toISOString(),
        EndDate: end.toISOString(),
        MaxEntriesReturned: MAX_ENTRIES,
      },
    },
  };
}

/** The action Outlook on the web itself uses for its calendar views. */
function getCalendarViewBody(start, end) {
  return {
    __type: "GetCalendarViewJsonRequest:#Exchange",
    Header: {
      __type: "JsonRequestHeaders:#Exchange",
      RequestServerVersion: "Exchange2013",
    },
    Body: {
      __type: "GetCalendarViewRequest:#Exchange",
      CalendarId: {
        __type: "TargetFolderId:#Exchange",
        BaseFolderId: { __type: "DistinguishedFolderId:#Exchange", Id: "calendar" },
      },
      RangeStart: start.toISOString(),
      RangeEnd: end.toISOString(),
    },
  };
}

function mailboxOf(x) {
  const m = x?.Mailbox || x;
  if (!m) return null;
  const email = m.EmailAddress && m.EmailAddress.includes("@") ? m.EmailAddress : "";
  const name = m.Name || "";
  return email || name ? { name, email } : null;
}

/**
 * @typedef {{exchangeId: string, changeKey: string, subject: string,
 *   start: string, end: string, allDay: boolean, location: string,
 *   organizer: {name: string, email: string}|null, freeBusy: string,
 *   cancelled: boolean, sensitivity: string, preview: string}} OwaEvent
 */

/** Normalise one Exchange CalendarItem, or null when it cannot be placed. */
export function toEvent(item) {
  const exchangeId = item?.ItemId?.Id;
  if (!exchangeId || !item.Start || !item.End) return null;
  const location =
    typeof item.Location === "string" ? item.Location : item.Location?.DisplayName || "";
  return {
    exchangeId,
    changeKey: item.ItemId.ChangeKey || "",
    subject: item.Subject || "",
    start: item.Start,
    end: item.End,
    allDay: !!item.IsAllDayEvent,
    location,
    organizer: mailboxOf(item.Organizer),
    freeBusy: item.LegacyFreeBusyStatus || item.FreeBusyType || "",
    cancelled: !!item.IsCancelled,
    sensitivity: item.Sensitivity || "",
    preview: item.Preview || "",
  };
}

/**
 * Every event (occurrences expanded) in [start, end).
 * @returns {Promise<{events: OwaEvent[], complete: boolean}>}
 */
export async function fetchCalendarView({ user, accountId, start, end }) {
  let items;
  let complete;
  try {
    const json = await owaCall({
      user,
      accountId,
      action: "FindItem",
      body: calendarViewBody(start, end),
    });
    const folder = firstResponse(json, "FindItem").RootFolder || {};
    items = folder.Items || [];
    // Exchange says whether the window was cut short by MaxEntriesReturned.
    complete = folder.IncludesLastItemInRange !== false;
  } catch (err) {
    // A server that rejects the FindItem shape answers 500; try OWA's own action.
    if (err.status !== 500) throw err;
    const json = await owaCall({
      user,
      accountId,
      action: "GetCalendarView",
      body: getCalendarViewBody(start, end),
    });
    const body = json?.Body || json;
    if (body.ResponseClass && body.ResponseClass !== "Success") {
      throw new Error(
        `Outlook on the web GetCalendarView: ${body.ResponseCode || body.ResponseClass} ${body.MessageText || ""}`.trim(),
      );
    }
    items = body.Items || body.CalendarItems;
    if (!Array.isArray(items)) {
      throw new Error("Outlook on the web GetCalendarView returned no item list.");
    }
    complete = true;
  }
  return { events: items.map(toEvent).filter(Boolean), complete };
}
