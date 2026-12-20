import type { EditorView } from 'prosemirror-view';
import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorLocale } from './localization.js';
import { type ResolvedWordRevisionPolicy } from './revision-policy.js';
export declare function refreshEditorControls(toolbar: HTMLElement | undefined, view: EditorView | undefined, model: DocumentModel, readOnly: boolean, collaboration: boolean, locale: EditorLocale, language: string, printPageStatus?: {
    current: number;
    total: number;
} | null, commentsOpen?: boolean, canEditComments?: boolean, canAuthorStyles?: boolean, printLayout?: boolean, revisions?: {
    policy: ResolvedWordRevisionPolicy;
    author: string;
}): {
    pageText: string;
    wordText: string;
} | undefined;
