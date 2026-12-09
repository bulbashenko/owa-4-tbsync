// Pack src/ into dist/owa-4-tbsync-<version>.xpi. Needs the `zip` command.
//
// Only src/ ships. Tests, scripts and docs stay out of the add-on.

import { execFileSync } from "node:child_process";
import { mkdirSync, readFileSync, rmSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const src = join(root, "src");
const { version } = JSON.parse(readFileSync(join(src, "manifest.json"), "utf8"));
const out = join(root, "dist", `owa-4-tbsync-${version}.xpi`);

mkdirSync(dirname(out), { recursive: true });
rmSync(out, { force: true });
// -X: no extra file attributes, so the same tree packs to the same bytes.
execFileSync("zip", ["-r", "-X", "-q", out, ".", "-x", "*.DS_Store"], { cwd: src, stdio: "inherit" });
console.log(`built ${out}`);
