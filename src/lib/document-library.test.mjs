import assert from "node:assert/strict";
import test from "node:test";
import { createDocumentKey, getLibraryDocuments } from "./document-library.mjs";

test("library includes saved and legacy Word documents but excludes custom files and private session files", () => {
  const items = [
    { key: "document-new", title: "New", html: "<p>new</p>", text: "new", savedAt: 20 },
    { key: "custom-font", name: "Reader.woff2", bytes: new ArrayBuffer(0) },
    { key: "session-temp", title: "Temporary", html: "<p>temp</p>", text: "temp", savedAt: 30 },
    { key: "current-document", title: "Legacy", html: "<p>old</p>", text: "old", savedAt: 10 },
  ];

  assert.deepEqual(getLibraryDocuments(items).map(({ key }) => key), ["document-new", "current-document"]);
});

test("new private-session documents use a non-persistent key namespace", () => {
  assert.equal(createDocumentKey(false, "a1"), "document-a1");
  assert.equal(createDocumentKey(true, "a1"), "session-a1");
});
