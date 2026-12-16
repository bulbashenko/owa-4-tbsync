# Vendored files

Third-party files bundled in this add-on, each unmodified and byte-identical
to the upstream file its URL names. Both libraries come from TbSync
(jobisoft/TbSync) at commit a67e183aebc5292b86343961baff44a82ae0ccd3, the
TbSync 5.3.9 release. Licence of all of them: MPL-2.0.

## TbSync protocol library

Licence: MPL-2.0

vendor/tbsync/address-book.mjs: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/common/protocol/address-book.mjs
vendor/tbsync/calendar.mjs: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/common/protocol/calendar.mjs
vendor/tbsync/changelog-core.mjs: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/common/protocol/changelog-core.mjs
vendor/tbsync/change-queue.mjs: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/common/protocol/change-queue.mjs
vendor/tbsync/protocol.mjs: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/common/protocol/protocol.mjs
vendor/tbsync/provider.mjs: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/common/protocol/provider.mjs
vendor/tbsync/status.mjs: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/common/protocol/status.mjs
vendor/tbsync/storage-queue.mjs: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/common/protocol/storage-queue.mjs

## Calendar Experiments API

Licence: MPL-2.0

experiments/calendar/child/ext-calendar-provider-actor.sys.mjs: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/child/ext-calendar-provider-actor.sys.mjs
experiments/calendar/child/ext-calendar-timezones.js: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/child/ext-calendar-timezones.js
experiments/calendar/ext-calendar-utils.sys.mjs: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/ext-calendar-utils.sys.mjs
experiments/calendar/parent/ext-calendar-calendars.js: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/parent/ext-calendar-calendars.js
experiments/calendar/parent/ext-calendar-items.js: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/parent/ext-calendar-items.js
experiments/calendar/parent/ext-calendar-provider.js: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/parent/ext-calendar-provider.js
experiments/calendar/parent/ext-calendar-timezones.js: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/parent/ext-calendar-timezones.js
experiments/calendar/parent/ext-calendarItemAction.js: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/parent/ext-calendarItemAction.js
experiments/calendar/parent/ext-calendarItemDetails.js: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/parent/ext-calendarItemDetails.js
experiments/calendar/schema/calendar-calendars.json: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/schema/calendar-calendars.json
experiments/calendar/schema/calendar-items.json: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/schema/calendar-items.json
experiments/calendar/schema/calendar-provider.json: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/schema/calendar-provider.json
experiments/calendar/schema/calendar-timezones.json: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/schema/calendar-timezones.json
experiments/calendar/schema/calendarItemAction.json: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/schema/calendarItemAction.json
experiments/calendar/schema/calendarItemDetails.json: https://raw.githubusercontent.com/jobisoft/TbSync/a67e183aebc5292b86343961baff44a82ae0ccd3/src/experiments/calendar/schema/calendarItemDetails.json

## Notes

- The protocol library must match TbSync exactly: TbSync refuses a provider
  whose PROTOCOL_VERSION (here 3) differs from its own. Upgrade it together
  with the TbSync release the add-on targets.
- TbSync's copy of the calendar Experiment is itself an exact copy of
  thunderbird/webext-experiments, pull request #75 (branch
  compatibility-for-160-and-other-fixes, commit
  78b584e4250d294f1554f5b27e524a583763c57b). EAS-4-TbSync ships the same
  files.
- The manifest registers only the calendar_provider, calendar_calendars,
  calendar_items and calendar_timezones APIs. The calendarItemAction and
  calendarItemDetails files are kept so the folder stays byte-identical to
  upstream.
- Never edit these files here. Refresh them with scripts/vendor.sh, check
  them with scripts/vendor.sh --check, and update the commit in every URL
  above.
