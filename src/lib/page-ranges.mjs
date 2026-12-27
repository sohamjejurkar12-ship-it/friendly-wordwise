export function parsePageRanges(value, pageCount) {
  const groups = String(value).split(",").map((part) => part.trim()).filter(Boolean);
  if (!groups.length) throw new Error("Enter page ranges such as 1-3,5.");

  return groups.map((group) => {
    const match = /^(\d+)(?:\s*-\s*(\d+))?$/.exec(group);
    if (!match) throw new Error(`Invalid page range: ${group}. Use examples like 2 or 1-3.`);
    const first = Number(match[1]);
    const last = Number(match[2] || match[1]);
    if (first < 1 || last < first || last > pageCount) {
      throw new Error(`Range ${group} is outside this PDF's ${pageCount} pages.`);
    }
    return { first, last, indexes: Array.from({ length: last - first + 1 }, (_, offset) => first + offset - 1) };
  });
}
