import type { PptxSlide } from 'ooxml-core/pptx';
import type { CollaborationLivePatcher } from './collaboration-live-patch.js';
/** The text an inline editor holds that the slides do not have yet. */
export interface InlineTextDraft {
    /** The slide the edited element is on, when known. */
    readonly slideId?: string | undefined;
    readonly elementId: string;
    readonly text: string;
}
/** What receives drafts: the shared autosave engine. */
export interface InlineTextDraftSink {
    noteInlineDraft(draft: InlineTextDraft | null): void;
}
/**
 * Report one keystroke of inline text: the collaboration preview and the
 * autosave draft. `elementId` null (the editor closed) clears the draft.
 */
export declare function reportInlineTextDraft(targets: {
    readonly livePatcher?: CollaborationLivePatcher | null | undefined;
    readonly autosave?: InlineTextDraftSink | null | undefined;
}, slide: PptxSlide | undefined, elementId: string | null | undefined, text: string): void;
/**
 * The slides with `draft` written into its element (text and remapped runs),
 * or the same array when there is nothing to apply.
 */
export declare function applyInlineTextDraft<S extends PptxSlide>(slides: readonly S[], draft: InlineTextDraft | null | undefined): readonly S[];
//# sourceMappingURL=autosave-inline-draft.d.ts.map