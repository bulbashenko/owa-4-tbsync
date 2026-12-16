# OWA-4-TbSync

An **Outlook on the web (OWA) provider for [TbSync](https://github.com/jobisoft/TbSync)**.
It brings your Microsoft 365 **contacts**, **calendar** and your organisation's
**directory (Global Address List)** into Thunderbird.

It signs in **the way you sign in to webmail**, so it works on tenants whose
Conditional Access blocks third-party apps, ActiveSync or EWS OAuth. On those
tenants other Exchange sync tools are turned away.

> **Status: 0.1.0, first release.** The sync is **one-way and read-only**.
> Changes on the server show up in Thunderbird. Nothing is written back yet.
> Tried in a real Thunderbird against a real Microsoft 365 tenant, besides the
> unit tests and a stubbed end-to-end smoke test. Bug reports are welcome.

## When to use it, and when not

If your tenant allows it, use **[EAS-4-TbSync](https://github.com/jobisoft/EAS-4-TbSync)**.
It is mature and syncs in both directions.

Use OWA-4-TbSync when EAS-4-TbSync cannot connect, because your organisation:

- blocks Exchange ActiveSync or EWS, or
- allows only Microsoft's own apps (no admin approval for third-party OAuth apps).

The idea comes from [Directorium](https://github.com/bulbashenko/directorium),
a standalone add-on from the same author. OWA-4-TbSync reuses its
Outlook-on-the-web client, inside TbSync's account manager and sync scheduler.

## What it does

| | |
|---|---|
| **Contacts** | Your Exchange *Contacts* folder is mirrored into an address book called "Contacts — *account*". |
| **Calendar** | Your default calendar is mirrored into a read-only calendar, "Calendar — *account*", covering 30 days back to 180 days ahead. Recurring meetings appear as their individual occurrences. |
| **Directory** | A searchable address book named after your organisation (e.g. `contoso.com`). It searches the Global Address List live as you type a recipient. It can be renamed or turned off in the account settings. |
| **Several accounts** | Each mailbox is its own TbSync account. |

TbSync schedules the syncs and shows their status. The calendar's *Synchronize*
button asks TbSync for a sync.

## Requirements

- Thunderbird **153–165**. The check is against the Gecko platform version (`platform.ini`), which can be one ahead of the version Thunderbird reports in its dialogs. TbSync 5.3.9 itself declares up to 160 and relies on the range addons.thunderbird.net gives it.
- **TbSync 5.3.x**, speaking protocol version 3.

## Install (development)

1. Install TbSync 5.3.x.
2. `npm run build`. This writes `dist/owa-4-tbsync-<version>.xpi`.
3. In Thunderbird, go to **Tools → Developer Tools → Debug Add-ons** and choose
   **Load Temporary Add-on…**. Pick the `.xpi`, not the `src/` folder: the
   calendar Experiment needs packed paths.
4. Open **TbSync → Add account → Outlook on the web (OWA)**. Click **Sign in**,
   sign in to Outlook on the web in the tab that opens, and wait until the
   mailbox has loaded.
5. In TbSync, click **Connect** on the new account.

**Keep the Outlook tab open.** An open Outlook tab keeps the sign-in fresh. If
it is closed, the provider renews the sign-in by loading your mailbox in a
background tab. This works for as long as your Microsoft session lasts. After
that, TbSync shows **Sign in again**.

## How it works

```
You sign in to Outlook on the web in a Thunderbird tab
   (Microsoft's own first-party client, which passes Conditional Access)
        │
        ▼
webRequest.onSendHeaders sees the page's own "Authorization: Bearer …"
   ── filed under its owner (tenant/object id from the token), in this add-on's storage
        │
        ▼
The provider calls Outlook on the web's own API, /owa/service.svc, with it:
   FindPeople (contacts)  ──►  address book     (TbSync folder "Contacts")
   FindItem CalendarView  ──►  read-only calendar (TbSync folder "Calendar")
   FindPeople (directory) ──►  live directory search (beside the account)
```

The token never leaves your computer. It is sent only to the Outlook on the
web server that issued it, and is never stored in TbSync's account data.

What the add-on reads, sends and stores is set out in [PRIVACY.md](PRIVACY.md).

## Layout

| Path | Role |
|---|---|
| `src/background.mjs` | Entry point: token capture, calendar type, provider |
| `src/modules/owa-provider.mjs` | The TbSync provider (`TbSyncProviderImplementation` subclass) |
| `src/modules/owa/tokens.mjs` | Token capture, interactive and background sign-in |
| `src/modules/owa/service.mjs` | One `/owa/service.svc` call, with retry after a refresh |
| `src/modules/owa/people.mjs`, `calendar.mjs` | FindPeople, CalendarView |
| `src/modules/codec/` | Persona → vCard, event → iCalendar (pure) |
| `src/modules/sync/` | Planning (pure) and applying the mirror |
| `src/modules/gal.mjs` | The directory search address book |
| `src/modules/calendar-target.mjs` | This add-on as a calendar provider |
| `src/dialogs/` | Setup and account settings windows |
| `src/vendor/tbsync/`, `src/experiments/calendar/` | Vendored from TbSync, see [src/VENDOR.md](src/VENDOR.md) |

## Develop

```
npm test               # unit tests + smoke test (Node 20+, no Thunderbird)
npm run build          # dist/owa-4-tbsync-<version>.xpi
npm run vendor:check -- ../TbSync   # vendored files still match TbSync?
npm run vendor -- ../TbSync         # refresh them from a TbSync checkout
```

`test/smoke/provider.smoke.mjs` loads the real background page against
stubbed WebExtension APIs. It plays TbSync's side of the port and a fake
Outlook on the web, and walks through setup, sync, re-sync, directory search
and disconnect.

## Known limitations

- **Read-only.** Edits made in Thunderbird are not sent to the server. Cards
  you add to the synced address book yourself are left alone.
- Only the **default** Contacts folder and calendar. Other folders, shared
  calendars and tasks are not synced yet.
- The background sign-in renewal opens whichever mailbox the Microsoft
  cookies resolve to. With several accounts, keep one Outlook tab open per
  account.
- If you delete a synced address book or calendar by hand, the next sync
  recreates it. Disable the folder in TbSync instead.

## Roadmap

- [ ] Harden from what more tenants and users report
- [ ] Two-way contacts (CreateItem / UpdateItem / DeleteItem on service.svc,
      tracked with TbSync's changelog)
- [ ] Two-way calendar, answering invitations
- [ ] Discover all contact folders and calendars, not just the defaults
- [ ] Tasks

## License

[MPL-2.0](LICENSE).
