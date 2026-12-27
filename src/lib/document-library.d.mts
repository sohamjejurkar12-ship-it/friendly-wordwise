export type DocumentRecord = { key: string; savedAt: number; html: string; text: string };

export function createDocumentKey(privateMode: boolean, id: string): string;
export function sortDocuments<T extends { savedAt: number }>(documents: T[]): T[];
export function getLibraryDocuments<T extends { key: string; savedAt: number; html: string; text: string }>(items: T[]): T[];
