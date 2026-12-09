/**
 * The Outlook on the web provider for TbSync.
 *
 * TbSync owns the account and folder rows; this class answers its commands.
 * An account row carries, in `custom`:
 *
 *   user     "<tenant>/<object id>" - whose captured token the account uses
 *   email    the signed-in address (names, the directory's default name)
 *   tenant   Azure tenant id
 *   anchor   X-AnchorMailbox routing value Outlook used
 *   owaUrl   which Outlook on the web origin the account signed in on
 *   gal      false to hide the organisation directory (default: shown)
 *   galName  the directory's name, when the user changed it
 *
 * Each account has two folders, both read-only mirrors of the server:
 * the Contacts folder (an address book) and the default calendar.
 */

import {
  ERR,
  TbSyncProviderImplementation,
  error,
  ok,
  withCode,
} from "../vendor/tbsync/provider.mjs";
import * as addressBook from "../vendor/tbsync/address-book.mjs";
import * as calendarStore from "../vendor/tbsync/calendar.mjs";
import { CALENDAR_URL, calendarType } from "./calendar-target.mjs";
import { disableGal, galName, reconcileAllGal, reconcileGal } from "./gal.mjs";
import { setSyncSignalResolver } from "./owa/service.mjs";
import {
  DEFAULT_OWA_URL,
  OWA_ORIGINS,
  forgetToken,
  freshToken,
  needsRefresh,
  signIn,
  silentRefresh,
  tokenStatus,
} from "./owa/tokens.mjs";
import { syncCalendar } from "./sync/calendar.mjs";
import { syncContacts } from "./sync/contacts.mjs";

/** The two folders every account has. */
function defaultFolders() {
  return [
    {
      folderId: `f-${crypto.randomUUID()}`,
      targetType: "contacts",
      displayName: "Contacts",
      readOnly: true,
      selected: true,
      orderIndex: 0,
    },
    {
      folderId: `f-${crypto.randomUUID()}`,
      targetType: "calendars",
      displayName: "Calendar",
      readOnly: true,
      selected: true,
      orderIndex: 1,
    },
  ];
}

/** The local name for a folder's address book or calendar. Keeps the user's
 *  rename (`targetName` outlives the binding on purpose). */
function targetNameFor(folder, account) {
  const stored = folder?.targetName?.trim?.();
  if (stored) return stored;
  return `${folder.displayName} — ${account.accountName}`;
}

export class OwaProvider extends TbSyncProviderImplementation {
  constructor() {
    super({
      name: "Outlook on the web (OWA)",
      shortName: "owa",
      icons: { 32: "icons/owa-32.svg", 64: "icons/owa-64.svg" },
      setupPath: "dialogs/setup/setup.html",
      setupWidth: 520,
      setupHeight: 560,
      configPath: "dialogs/config/config.html",
      configWidth: 520,
      configHeight: 600,
      capabilities: {
        folderTypes: ["contacts", "calendars"],
        supportsReadOnly: true,
        multipleAccounts: true,
        hasSetupPopup: true,
        hasConfigPopup: true,
      },
      logPrefix: "[owa-4-tbsync]",
    });
    // A cancel must drop a request in flight, not wait for the server.
    setSyncSignalResolver((accountId) => this.syncSignal(accountId));
  }

  // ── Connection ─────────────────────────────────────────────────────────

  async onConnectedToHost() {
    await reconcileAllGal(this);
    return null;
  }

  // ── Sync ───────────────────────────────────────────────────────────────

  async onSyncAccount({ accountId }) {
    const ctx = await this.#loadContext(accountId);
    this.reportSyncState({ accountId, syncState: "prepare" });
    // Fail the whole account early, and as an auth error, when there is no
    // usable sign-in: TbSync then offers "Sign in again" instead of marking
    // every folder broken.
    await freshToken(this.#userOf(ctx));
    if (!ctx.folders.length) {
      await this.pushFolderList({ accountId, folders: defaultFolders() });
    }
    return ok();
  }

  async onSyncFolder({ accountId, folderId }) {
    const ctx = await this.#loadContext(accountId);
    const user = this.#userOf(ctx);
    let folder = ctx.folders.find((f) => f.folderId === folderId);
    if (!folder) throw withCode(new Error("unknown folder"), ERR.UNKNOWN_FOLDER);

    if (folder.targetType === "contacts") {
      folder = await this.#ensureBook(ctx, folder);
      return syncContacts({ provider: this, accountId, folderId, targetID: folder.targetID, user });
    }
    if (folder.targetType === "calendars") {
      folder = await this.#ensureCalendar(ctx, folder);
      return syncCalendar({ provider: this, accountId, folderId, targetID: folder.targetID, user });
    }
    this.reportSyncState({ accountId, folderId, syncState: "sync" });
    return ok();
  }

  /** The address book behind a contacts folder, created when missing (first
   *  sync, or the user deleted it). */
  async #ensureBook(ctx, folder) {
    if (folder.targetID && (await addressBook.bookExists(folder.targetID))) return folder;
    const targetName = targetNameFor(folder, ctx.account);
    const targetID = await addressBook.createBook(targetName);
    await this.updateFolder({
      accountId: ctx.account.accountId,
      folderId: folder.folderId,
      patch: { targetID, targetName },
    });
    return { ...folder, targetID, targetName };
  }

  /** The calendar behind a calendar folder, created when missing. */
  async #ensureCalendar(ctx, folder) {
    if (folder.targetID && (await calendarStore.calendarExists(folder.targetID))) {
      return folder;
    }
    const targetName = targetNameFor(folder, ctx.account);
    const targetColor = folder.targetColor || (await calendarStore.pickCalendarColor());
    const email = ctx.account.custom?.email;
    const targetID = await calendarStore.createCalendar({
      name: targetName,
      kind: "events",
      color: targetColor,
      type: calendarType(),
      url: CALENDAR_URL,
      ...(email ? { organizer: `mailto:${email}`, organizerName: ctx.account.accountName } : {}),
    });
    await calendarStore.setCalendarReadOnly(targetID, true);
    await this.updateFolder({
      accountId: ctx.account.accountId,
      folderId: folder.folderId,
      patch: { targetID, targetName, targetColor },
    });
    return { ...folder, targetID, targetName, targetColor };
  }

  /** Hourly housekeeping: renew the sign-in before it lapses, so a sync or a
   *  directory search never has to wait for a refresh tab. */
  async onMaintain({ accountId }) {
    const rv = await this.getAccount(accountId);
    const user = rv?.account?.custom?.user;
    if (!user || !(await needsRefresh(user))) return { done: false };
    const refreshed = await silentRefresh(user);
    this.reportEventLog({
      level: refreshed ? "debug" : "info",
      accountId,
      message: refreshed
        ? "[auth] sign-in renewed in the background"
        : "[auth] could not renew the sign-in in the background; it will need a manual sign-in once it expires",
    });
    return { done: !!refreshed };
  }

  // ── Account / folder lifecycle ─────────────────────────────────────────

  async onAccountEnabled({ accountId }) {
    const ctx = await this.#loadContext(accountId);
    if (!ctx.folders.length) {
      await this.pushFolderList({ accountId, folders: defaultFolders() });
    }
    await reconcileGal(this, { ...ctx.account, enabled: true });
    return null;
  }

  async onAccountDisabled({ accountId }) {
    // Never delete the address book or calendar here: TbSync does that right
    // after, whether or not we answer.
    await disableGal(accountId);
    return null;
  }

  async onAccountDeleted({ accountId }) {
    await disableGal(accountId);
    // Forget the token once no other account signs in as the same person.
    try {
      const gone = (await this.getAccount(accountId))?.account?.custom?.user;
      const others = (await this.listAccounts()).filter(
        (a) => a.accountId !== accountId && a.custom?.user === gone,
      );
      if (gone && !others.length) await forgetToken(gone);
    } catch {
      /* the row may already be gone; the token is then simply kept */
    }
    return null;
  }

  async onFolderDisabled({ accountId, folderId }) {
    // Unbind before TbSync deletes the target, keeping the name and colour
    // for the next time the folder is enabled.
    await this.updateFolder({ accountId, folderId, patch: { targetID: null } });
    return null;
  }

  async onGetSortedFolders({ accountId }) {
    const rv = await this.getAccount(accountId);
    return (rv?.folders ?? [])
      .slice()
      .sort((a, b) => (a.orderIndex ?? 0) - (b.orderIndex ?? 0))
      .map((f) => ({
        folderId: f.folderId,
        targetType: f.targetType,
        displayName: f.displayName,
        readOnly: true,
        selected: f.selected ?? false,
      }));
  }

  // ── Authentication ─────────────────────────────────────────────────────

  /** "Sign in again": open Outlook on the web and wait for the same person's
   *  token. A different person signing in is refused - that would quietly
   *  turn this account into someone else's mailbox. */
  async onReauthenticate({ accountId }) {
    try {
      await this.#signInAgain(await this.#loadContext(accountId));
      return ok();
    } catch (err) {
      return error(err?.message ?? "Sign-in failed", err?.code ?? ERR.AUTH);
    }
  }

  async #signInAgain(ctx) {
    const custom = ctx.account.custom ?? {};
    const got = await signIn({ owaUrl: custom.owaUrl || DEFAULT_OWA_URL, user: custom.user });
    await this.updateAccount({
      accountId: ctx.account.accountId,
      patch: { custom: { email: got.email || custom.email, anchor: got.anchor, owaUrl: got.owaUrl } },
    });
    return got;
  }

  // ── Entry points for our own dialogs ───────────────────────────────────

  /**
   * Setup: sign in, and return what the setup page hands to TbSync. The row
   * itself is created by the base class once the page posts
   * `tbsync-setup-completed`.
   */
  async setupAccount({ owaUrl, accountName }) {
    const origin = OWA_ORIGINS.includes(owaUrl) ? owaUrl : DEFAULT_OWA_URL;
    const who = await signIn({ owaUrl: origin });
    const existing = (await this.listAccounts()).find((a) => a.custom?.user === who.user);
    if (existing) {
      throw new Error(
        `${who.email || "This mailbox"} is already set up as “${existing.accountName}”.`,
      );
    }
    return {
      accountName: (accountName ?? "").trim() || who.email || "Outlook",
      initialFolders: defaultFolders(),
      custom: {
        user: who.user,
        email: who.email,
        tenant: who.tenant,
        anchor: who.anchor,
        owaUrl: who.owaUrl,
        gal: true,
      },
    };
  }

  /** What the config popup shows. Never includes the token. */
  async getAccountForConfig(accountId) {
    const ctx = await this.#loadContext(accountId);
    const custom = ctx.account.custom ?? {};
    return {
      accountId,
      accountName: ctx.account.accountName,
      enabled: ctx.account.enabled !== false,
      email: custom.email ?? "",
      owaUrl: custom.owaUrl ?? DEFAULT_OWA_URL,
      gal: custom.gal !== false,
      galName: galName(ctx.account),
      status: await tokenStatus(custom.user),
    };
  }

  /** Save the config popup's allow-listed fields. */
  async saveAccountFromConfig({ accountId, patch }) {
    const ctx = await this.#loadContext(accountId);
    const top = {};
    const custom = {};
    if ("accountName" in patch) {
      const name = String(patch.accountName ?? "").trim();
      if (!name) throw new Error("The account name cannot be empty.");
      top.accountName = name;
    }
    if ("galName" in patch) custom.galName = String(patch.galName ?? "").trim() || null;
    if ("gal" in patch) custom.gal = !!patch.gal;
    const outgoing = { ...top, ...(Object.keys(custom).length ? { custom } : {}) };
    if (Object.keys(outgoing).length) await this.updateAccount({ accountId, patch: outgoing });
    const fresh = await this.#loadContext(accountId);
    await reconcileGal(this, fresh.account);
    return this.getAccountForConfig(accountId);
  }

  /** "Open Outlook" in the config popup: an interactive sign-in. */
  async signInFromConfig(accountId) {
    const ctx = await this.#loadContext(accountId);
    await this.#signInAgain(ctx);
    return this.getAccountForConfig(accountId);
  }

  // ── Private ────────────────────────────────────────────────────────────

  async #loadContext(accountId) {
    const rv = await this.getAccount(accountId);
    if (!rv?.account) throw withCode(new Error("unknown account"), ERR.UNKNOWN_ACCOUNT);
    return { account: rv.account, folders: rv.folders ?? [] };
  }

  #userOf(ctx) {
    const user = ctx.account.custom?.user;
    if (!user) {
      throw withCode(new Error("This account has no Outlook on the web sign-in."), ERR.AUTH);
    }
    return user;
  }
}
