const LEGACY_DOCUMENT_KEY = "current-document";

export function createDocumentKey(privateMode, id) {
  return `${privateMode ? "session" : "document"}-${id}`;
}

export function sortDocuments(documents) {
  return [...documents].sort((a, b) => b.savedAt - a.savedAt);
}

export function getLibraryDocuments(items) {
  const documents = items.filter((item) =>
    item &&
    typeof item.key === "string" &&
    (item.key === LEGACY_DOCUMENT_KEY || item.key.startsWith("document-")) &&
    typeof item.html === "string" &&
    typeof item.text === "string"
  );
  return sortDocuments(documents);
}
