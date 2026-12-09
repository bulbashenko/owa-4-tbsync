/**
 * Provider entry point.
 *
 * Order matters, and everything here runs at the top level on purpose:
 *   1. token capture, so the first request of an Outlook tab that was already
 *      open at startup is seen;
 *   2. the calendar type, before Thunderbird reads the calendars of the
 *      profile - a calendar of an unclaimed type comes up disabled;
 *   3. the provider, whose `init()` announces it to TbSync.
 */

import { registerCalendarProvider, setCalendarHost } from "./modules/calendar-target.mjs";
import { OwaProvider } from "./modules/owa-provider.mjs";
import { installTokenCapture } from "./modules/owa/tokens.mjs";

installTokenCapture();
registerCalendarProvider();

const provider = new OwaProvider();
setCalendarHost(provider);

// Messages from our own dialogs (setup.html, config.html).
const MESSAGE_HANDLERS = {
  "owa.setup": (msg) =>
    provider.setupAccount({ owaUrl: msg.owaUrl, accountName: msg.accountName }),
  "owa.getAccount": (msg) => provider.getAccountForConfig(msg.accountId),
  "owa.saveAccount": (msg) =>
    provider.saveAccountFromConfig({ accountId: msg.accountId, patch: msg.patch ?? {} }),
  "owa.signIn": (msg) => provider.signInFromConfig(msg.accountId),
};

/** Errors come back as data: `runtime.sendMessage` drops `Error.code`, and
 *  the dialogs need it to tell a cancel from a failure. */
async function replyEnvelope(handler, msg) {
  try {
    return { ok: true, result: await handler(msg) };
  } catch (err) {
    return { ok: false, error: err?.message ?? String(err), code: err?.code ?? null };
  }
}

// Deliberately not async: an async listener would claim every message,
// including `tbsync-setup-completed`, which the base class answers.
browser.runtime.onMessage.addListener((msg) => {
  const handler = MESSAGE_HANDLERS[msg?.type];
  if (!handler) return;
  return replyEnvelope(handler, msg);
});

provider.init();
