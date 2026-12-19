import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

import { worseThan, type Baseline } from "./baseline.ts";
import { BRIEFS } from "./briefs.ts";

const before: Baseline = { a: { formulas: 10, charts: 1, words: 50, weakProse: 0, pages: 2 } };

test("the same or better results pass, and so does a new brief", () => {
  assert.deepEqual(worseThan(before, before), []);
  assert.deepEqual(worseThan(before, { a: { formulas: 12, charts: 2, words: 60, weakProse: 0, pages: 1 }, b: { charts: 0 } }), []);
});

test("each kind of loss is named", () => {
  assert.deepEqual(worseThan(before, { a: { formulas: 9, charts: 1, words: 50, weakProse: 12, pages: 2 } }), ["a: formulas fell from 10 to 9", "a: weakProse rose from 0 to 12"]);
  assert.deepEqual(worseThan(before, { a: { charts: 1, words: 50, weakProse: 0, pages: 2 } }), ["a: formulas fell from 10 to none"]);
  assert.deepEqual(worseThan(before, {}), ["a: the brief is gone"]);
});

test("the saved baseline covers every brief", () => {
  const saved = JSON.parse(readFileSync(new URL("./baseline.json", import.meta.url), "utf8")) as Baseline;
  assert.deepEqual(Object.keys(saved).sort(), BRIEFS.map((b) => b.id).sort());
});
