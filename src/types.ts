export type ReaderTheme = 'light' | 'sepia' | 'dark';
export type ViewMode = 'reader' | 'page';
export type FontFamilyMode = 'serif' | 'sans';
export type LibraryTab = 'recent' | 'favorites' | 'samples';

export interface OutlineItem {
  id: string;
  level: number;
  text: string;
}

export interface ParsedDoc {
  html: string;
  plainText: string;
  wordCount: number;
  charCount: number;
  readingMinutes: number;
  previewText: string;
  outline: OutlineItem[];
}

export interface StoredDocument {
  id: string;
  name: string;
  size: number;
  openedAt: number;
  favorite: boolean;
  wordCount: number;
  readingMinutes: number;
  previewText: string;
  data: ArrayBuffer;
}

export interface StoredDocumentMeta {
  id: string;
  name: string;
  size: number;
  openedAt: number;
  favorite: boolean;
  wordCount: number;
  readingMinutes: number;
  previewText: string;
}

export interface ReaderPreferences {
  theme: ReaderTheme;
  viewMode: ViewMode;
  fontSize: number; // px in reader mode (14 - 26)
  fontFamily: FontFamilyMode;
  pageZoom: number; // percentage in page mode (50 - 200) or 0 for auto-fit
}
