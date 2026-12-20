import { type DocumentModel, type DocumentProtection } from 'ooxml-core/docx';
import { type EditorLocale } from './localization.js';
/** Holds a text editor (the body, a header, a note) to the document's protection. */
export declare const protectionPlugin: (host: {
    model(): DocumentModel;
    locale(): EditorLocale;
    reviewAuthor?(): string;
}) => import("prosemirror-state").Plugin<import("ooxml-core/docx/ui").EditableRange[]>;
/** Disables the commands the enforced protection forbids, and enables nothing it did not disable. */
export declare function syncProtectionControls(toolbar: HTMLElement, protection: DocumentProtection | undefined, locale: EditorLocale): void;
