/** The localStorage key of the choice (`"true"` or `"false"`). */
export declare const FONT_DOWNLOADS_KEY = "ooxml.docx.allowFontDownloads";
/** The reader's choice: the stored value, else the session's, else the default (off). */
export declare function readerAllowsFontDownloads(): boolean;
/** Records the reader's choice. */
export declare function setReaderAllowsFontDownloads(allow: boolean): void;
/** Forgets the choice (tests, and a reset). */
export declare function clearReaderFontDownloads(): void;
