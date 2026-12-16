#!/usr/bin/env bash
# Refresh, or with --check verify, the files vendored from TbSync:
#
#   TbSync/common/protocol/*.mjs (not *.test.mjs) -> src/vendor/tbsync/
#   TbSync/src/experiments/calendar/              -> src/experiments/calendar/
#
# The copies must stay byte-identical to TbSync's: TbSync refuses a provider
# whose PROTOCOL_VERSION differs from its own, and the calendar Experiment is
# the one TbSync and EAS-4-TbSync ship.
#
# Usage: scripts/vendor.sh [--check] [path/to/TbSync]   (default: ../TbSync)
set -euo pipefail

check=0
if [[ "${1:-}" == "--check" ]]; then check=1; shift; fi
here="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
tbsync="$(cd "${1:-$here/../TbSync}" && pwd)"

proto_src="$tbsync/common/protocol"
cal_src="$tbsync/src/experiments/calendar"
proto_dst="$here/src/vendor/tbsync"
cal_dst="$here/src/experiments/calendar"

[[ -d "$proto_src" && -d "$cal_src" ]] || { echo "not a TbSync checkout: $tbsync" >&2; exit 2; }

status=0
compare() { # src dst
  if ! diff -rq "$1" "$2" >/dev/null 2>&1; then
    echo "DRIFT: $2 differs from $1"
    diff -rq "$1" "$2" || true
    status=1
  fi
}

if (( check )); then
  tmp="$(mktemp -d)"; trap 'rm -rf "$tmp"' EXIT
  for f in "$proto_src"/*.mjs; do [[ "$f" == *.test.mjs ]] || cp "$f" "$tmp/"; done
  compare "$tmp" "$proto_dst"
  compare "$cal_src" "$cal_dst"
  (( status == 0 )) && echo "vendored files match $(git -C "$tbsync" rev-parse --short HEAD 2>/dev/null || echo "$tbsync")"
  exit $status
fi

rm -rf "$proto_dst" "$cal_dst"
mkdir -p "$proto_dst"
for f in "$proto_src"/*.mjs; do [[ "$f" == *.test.mjs ]] || cp "$f" "$proto_dst/"; done
cp -r "$cal_src" "$cal_dst"
echo "vendored from TbSync $(git -C "$tbsync" rev-parse HEAD 2>/dev/null || echo "$tbsync")"
echo "Put that commit in every source URL of src/VENDOR.md, then run npm test."
