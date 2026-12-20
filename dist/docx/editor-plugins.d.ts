import type { AutoCorrectOptions, DocumentModel } from 'ooxml-core/docx';
import type { EditorLocale } from './localization.js';
import { type ReviewMarkup } from './review-balloons.js';
import type { Plugin } from 'prosemirror-state';
import { type CommentThreadStore, type FieldSelection } from 'ooxml-core/docx/ui';
import { type ReviewDisplayMode } from './review-display.js';
import { type PasteOptionsButtonHost } from './paste-options-button.js';
/** What the body editor's plugins read from the editor element. */
export interface BodyPluginHost {
    model(): DocumentModel;
    /** The editor's locale, for marks drawn in the document (section breaks). */
    locale(): EditorLocale;
    autoCorrectOptions(): AutoCorrectOptions;
    /** Object URL of a picture bullet's image part, when its bytes are loaded. */
    pictureUrl?(partName: string, contentType: string): string | undefined;
    reviewAuthor(): string;
    /** `customization.forceTrackChanges`: recording stays on (see `forced-tracking.ts`). */
    forceTrackChanges?(): boolean;
    highlightEditableRegions?(): boolean;
    /** Whether each field is one unit whose result cannot be edited. */
    atomicFields?(): boolean;
    /** Whether run formatting may change inside content-locked controls. */
    contentLockAllowsFormatting?(): boolean;
    /** The selection came onto another field. */
    fieldSelect?(field: FieldSelection): void;
    reviewDisplayMode(): ReviewDisplayMode;
    /** Review > Show Markup (formatting and reviewers); everything when absent. */
    reviewMarkup?(): ReviewMarkup;
    insertNote(kind: 'footnote' | 'endnote'): void;
    showSearch(): void;
    /** Paste Special (Ctrl+Alt+V). */
    pasteSpecial?(): void;
    /** Where the Paste Options button is drawn; without it pastes are still tracked. */
    pasteOptions?: PasteOptionsButtonHost;
    /** Controller and collaboration plugins, in the order they apply. */
    extraPlugins: Plugin[];
    collaborationPlugins: Plugin[];
    yjs?: boolean;
    revisionIds?: ((kind: string) => string) | undefined;
    /** A collaboration room's comment threads; without it the document keeps its own. */
    commentThreads?: CommentThreadStore;
}
/** The main body editor's plugins: history, structure guards, style decorations, review and keys. */
export declare function bodyPlugins(host: BodyPluginHost): Plugin[];
