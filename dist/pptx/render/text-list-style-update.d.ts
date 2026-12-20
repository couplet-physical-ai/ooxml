import type { PptxElement, TextSegment, TextStyle } from 'ooxml-core/pptx';
import type { ParagraphBulletKind } from './bullet-toggle.js';
import type { InlineTextSelection } from './inline-selection-utils.js';
/** Keep paragraph metadata on the first run when character styling splits it. */
export declare function restoreParagraphMetadata(original: TextSegment[], updated: TextSegment[]): TextSegment[];
/**
 * How far a list switch made with a bare caret reaches.
 *
 * - `'paragraph'` (default, PowerPoint): Bullets / Numbering apply to the
 *   paragraph holding the caret, exactly as they apply to the paragraphs a
 *   range selection touches.
 * - `'list'` (opt-in, Word / Google Docs): switching a list paragraph between
 *   bullets and numbering converts the whole list around the caret; see
 *   {@link caretListParagraphRange}. Turning a list off, listing a plain
 *   paragraph and range selections are unaffected.
 */
export type ListConversionScope = 'paragraph' | 'list';
/** The PowerPoint behaviour, used whenever a host does not choose. */
export declare const DEFAULT_LIST_CONVERSION_SCOPE: ListConversionScope;
/** Options shared by the list-style entry points. */
export interface ListStyleUpdateOptions {
    /** Defaults to {@link DEFAULT_LIST_CONVERSION_SCOPE}. */
    readonly listConversionScope?: ListConversionScope;
}
/** Current kind at the first selected paragraph; otherwise the element default. */
export declare function selectedParagraphBulletKind(element: PptxElement, selection: InlineTextSelection | null): ParagraphBulletKind;
/**
 * Apply a list request to touched paragraphs, while accompanying character
 * styles retain their existing selection scope. A null selection means the
 * whole element, matching the existing editor contract. A bare caret touches
 * its own paragraph, as in PowerPoint, unless `options.listConversionScope` is
 * `'list'` (see {@link ListConversionScope}).
 */
export declare function applyListStyleUpdate(element: PptxElement, updates: Partial<TextStyle>, selection: InlineTextSelection | null, options?: ListStyleUpdateOptions): {
    patch: Partial<PptxElement>;
    selection: InlineTextSelection | null;
};
//# sourceMappingURL=text-list-style-update.d.ts.map