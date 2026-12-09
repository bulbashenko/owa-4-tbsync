import { test } from "node:test";
import assert from "node:assert/strict";
import { planMirror, syncWindow } from "../../src/modules/sync/plan.mjs";

const r = (key, stamp = "s") => ({ key, stamp });
const l = (localId, key, stamp = "s") => ({ localId, key, stamp });

test("creates, updates, removes and leaves alone", () => {
  const plan = planMirror(
    [r("a"), r("b", "new"), r("c")],
    [l("1", "b", "old"), l("2", "c"), l("3", "gone")],
  );
  assert.deepEqual(plan.create, ["a"]);
  assert.deepEqual(plan.update, [{ key: "b", localId: "1" }]);
  assert.deepEqual(plan.remove, ["3"]);
  assert.equal(plan.unchanged, 1);
});

test("an incomplete answer never removes", () => {
  const plan = planMirror([r("a")], [l("1", "a"), l("2", "b")], { complete: false });
  assert.deepEqual(plan.remove, []);
});

test("items that are not ours are never touched", () => {
  const plan = planMirror([], [l("1", null, null)]);
  assert.deepEqual(plan.remove, []);
});

test("duplicates: first server copy wins, extra local copies go", () => {
  const plan = planMirror([r("a", "1"), r("a", "2")], [l("1", "a", "1"), l("2", "a", "1")]);
  assert.deepEqual(plan.create, []);
  assert.deepEqual(plan.update, []);
  assert.deepEqual(plan.remove, ["2"]);
});

test("duplicate local copies are removed even from an incomplete answer", () => {
  const plan = planMirror([], [l("1", "a"), l("2", "a")], { complete: false });
  assert.deepEqual(plan.remove, ["2"]);
});

test("sync window is 30 days back, 180 ahead, on UTC midnights", () => {
  const { start, end } = syncWindow(new Date("2026-12-09T15:30:00Z"));
  assert.equal(start.toISOString(), "2026-11-09T00:00:00.000Z");
  assert.equal(end.toISOString(), "2027-06-07T00:00:00.000Z");
});
