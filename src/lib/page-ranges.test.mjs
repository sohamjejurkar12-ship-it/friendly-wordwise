import assert from "node:assert/strict";
import test from "node:test";
import { parsePageRanges } from "./page-ranges.mjs";

test("parses page ranges, whitespace, and single pages as zero-based indexes", () => {
  assert.deepEqual(parsePageRanges("1-3, 5, 8 - 10", 10), [
    { first: 1, last: 3, indexes: [0, 1, 2] },
    { first: 5, last: 5, indexes: [4] },
    { first: 8, last: 10, indexes: [7, 8, 9] },
  ]);
});

test("rejects empty, malformed, reversed, and out-of-bounds ranges", () => {
  assert.throws(() => parsePageRanges(" , ", 10), /Enter page ranges/);
  assert.throws(() => parsePageRanges("1-a", 10), /Invalid page range/);
  assert.throws(() => parsePageRanges("4-2", 10), /outside this PDF/);
  assert.throws(() => parsePageRanges("1-11", 10), /outside this PDF/);
});
