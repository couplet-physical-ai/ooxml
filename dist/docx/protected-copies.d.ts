import type { LoadedDocument } from 'ooxml-core/docx';
export declare function protectCopies(document: LoadedDocument, encrypt: (plain: Uint8Array) => Promise<Uint8Array>): void;
/** An edited copy of a protected document is saved with the same password. */
export declare function keepProtection(from: LoadedDocument, to: LoadedDocument): void;
export declare function protectedExtension(bytes: Uint8Array): string | undefined;
export declare function protectWordCopy(document: LoadedDocument, plain: Uint8Array): Promise<Uint8Array>;
