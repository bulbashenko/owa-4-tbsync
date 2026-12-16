// src/VENDOR.md must declare every vendored file, one "path: URL" line each,
// in the form addons.thunderbird.net verifies: an exact file on
// raw.githubusercontent.com, pinned to one commit.

import { test } from "node:test";
import assert from "node:assert/strict";
import { readdirSync, readFileSync } from "node:fs";
import { dirname, join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const src = resolve(dirname(fileURLToPath(import.meta.url)), "../../src");
const VENDORED = ["vendor/tbsync", "experiments/calendar"];

function filesUnder(dir) {
  return readdirSync(join(src, dir), { recursive: true, withFileTypes: true })
    .filter((e) => e.isFile())
    .map((e) => relative(src, join(e.parentPath, e.name)));
}

function declarations() {
  const out = new Map();
  for (const line of readFileSync(join(src, "VENDOR.md"), "utf8").split("\n")) {
    const m = /^(\S+): (https:\/\/\S+)$/.exec(line);
    if (m) {
      assert.ok(!out.has(m[1]), `${m[1]} is declared twice`);
      out.set(m[1], m[2]);
    }
  }
  return out;
}

test("every vendored file is declared, and nothing else", () => {
  const declared = [...declarations().keys()].sort();
  const shipped = VENDORED.flatMap(filesUnder).sort();
  assert.deepEqual(declared, shipped);
});

test("every source is the same file at one pinned TbSync commit", () => {
  const commits = new Set();
  for (const [path, url] of declarations()) {
    const m = /^https:\/\/raw\.githubusercontent\.com\/jobisoft\/TbSync\/([0-9a-f]{40})\/(.+)$/.exec(url);
    assert.ok(m, `${path}: not a commit-pinned raw.githubusercontent.com URL: ${url}`);
    commits.add(m[1]);
    const upstream = path.startsWith("vendor/tbsync/")
      ? `common/protocol/${path.slice("vendor/tbsync/".length)}`
      : `src/${path}`;
    assert.equal(m[2], upstream, `${path}: URL names another file`);
  }
  assert.equal(commits.size, 1, `several TbSync commits: ${[...commits].join(", ")}`);
});
