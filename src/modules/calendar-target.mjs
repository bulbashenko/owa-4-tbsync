/**
 * This add-on as a calendar provider.
 *
 * The calendars it supplies are of its own type, `ext-<add-on id>`, declared
 * by the `calendar_provider` manifest key and served by the bundled calendar
 * Experiment. The manifest declares them immutable: they are a mirror of
 * Exchange and nothing typed into them would reach the server, so Thunderbird
 * offers no editing at all.
 *
 * The only hook is the calendar asking to be refreshed - the Reload button.
 * We do not sync from here: TbSync owns the schedule, the status it shows
 * and the lock that keeps two runs apart, so the request is passed to it.
 */

export const CALENDAR_URL = "owa4tbsync://calendar";

/** The calendar type the platform derives from this add-on's id. */
export const calendarType = () => `ext-${browser.runtime.id}`;

let host = null;
let registered = false;

/** The provider, once constructed - the hook needs it to reach TbSync. */
export function setCalendarHost(provider) {
  host = provider;
}

/**
 * Claim our calendar type. Must run at the top level of the background page:
 * calendars of a type nobody has registered come up as disabled placeholders,
 * so the listeners have to exist by the time Thunderbird reads the profile.
 */
export function registerCalendarProvider() {
  if (registered) return;
  const provider = messenger.calendar?.provider;
  if (!provider) {
    console.warn("[owa-4-tbsync] calendar.provider API missing; no calendars");
    return;
  }
  const refresh = async (calendar) => {
    const targetID = calendar?.id;
    if (!targetID || !host) return;
    try {
      await host.requestSync({ parentId: targetID });
    } catch (err) {
      host.reportEventLog?.({
        level: "warning",
        message: `[calendar] sync request for "${calendar?.name ?? targetID}" failed: ${err?.message ?? String(err)}`,
      });
    }
  };
  provider.onSync.addListener(refresh);
  // The calendar's "reset" empties the cache. Our sync reads its state from
  // the cache itself, so an ordinary sync refills it.
  provider.onResetSync?.addListener(refresh);
  registered = true;
}
