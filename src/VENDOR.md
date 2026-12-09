# Vendored files

Files in this add-on that are maintained upstream. Never edit them here;
refresh them with `scripts/vendor.sh` and check them with
`scripts/vendor.sh --check`.

## TbSync protocol library

- **Files**: `vendor/tbsync/*`
- **Source**: [jobisoft/TbSync](https://github.com/jobisoft/TbSync),
  `common/protocol/` (all `*.mjs` except `*.test.mjs`), at commit
  `a67e183aebc5292b86343961baff44a82ae0ccd3` (TbSync 5.3.9, `PROTOCOL_VERSION` 3).
- **Why it must match**: TbSync refuses a provider whose protocol version is
  not exactly its own. Upgrade it together with the TbSync release you target.
- **License**: MPL-2.0

## Calendar Experiments API

- **Files**: `experiments/calendar/*`
- **Source**: TbSync's own copy, `src/experiments/calendar/` at the commit
  above. That is an exact copy of
  [thunderbird/webext-experiments](https://github.com/thunderbird/webext-experiments)
  `calendar/experiments/calendar` from pull request #75, branch
  `compatibility-for-160-and-other-fixes`, commit
  `78b584e4250d294f1554f5b27e524a583763c57b`. EAS-4-TbSync ships the same
  files.
- **Note**: the manifest registers only `calendar_provider`,
  `calendar_calendars`, `calendar_items` and `calendar_timezones`. The
  `calendarItemAction` / `calendarItemDetails` files are kept so the folder
  stays byte-identical to upstream.
- **License**: MPL-2.0
