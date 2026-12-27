export type PageRange = { first: number; last: number; indexes: number[] };
export function parsePageRanges(value: string, pageCount: number): PageRange[];
