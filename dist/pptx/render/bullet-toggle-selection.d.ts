/**
 * Selection-scoped Bullets / Numbering: PowerPoint applies the ribbon's list
 * buttons to the paragraphs the text selection intersects, and to the whole
 * body when the shape (not a text range) is selected. A host can opt in to
 * the Word / Google Docs behaviour for a bare caret with
 * `listConversionScope: 'list'` (see `ListConversionScope`).
 *
 * `toggleSelectionBullets` is the one decision every binding's Bullets /
 * Numbering click routes through: it rewrites only the in-scope paragraphs
 * via the existing paragraph-range setter and remaps the inline selection over the
 * marker segments it inserted or removed, so the binding can restore the
 * caret exactly where the user had it.
 */
import type { PptxElement, TextSegment } from 'ooxml-core/pptx';
import type { ElementBulletKind, ParagraphBulletKind } from './bullet-toggle.js';
import type { InlineTextSelection } from './inline-selection-utils.js';
import type { ListStyleUpdateOptions } from './text-list-style-update.js';
/** What a selection-scoped bullet edit hands back to the binding. */
export interface BulletToggleResult {
    /** The element patch to apply through the binding's update-element operation. */
    patch: Partial<PptxElement>;
    /** The selection remapped onto the new segments; `null` when there was none. */
    newSelection: InlineTextSelection | null;
}
/**
 * The list state the ribbon buttons should show for the current selection:
 * the kind shared by the paragraphs it intersects (every paragraph when there
 * is none), `'mixed'` when they disagree.
 *
 * @param segments - A fresher copy of the element's segments (a live inline
 *   edit); defaults to the element's own.
 */
export declare function selectionBulletKind(element: PptxElement, selection: InlineTextSelection | null, segments?: readonly TextSegment[]): ElementBulletKind;
/**
 * Set every paragraph the selection intersects to `kind` (every paragraph
 * when there is no selection; with `listConversionScope: 'list'`, the whole
 * list around a bare caret that switches a list paragraph to the other kind), returning the element patch and the selection
 * remapped onto the rewritten segments. Numbered paragraphs are counted
 * consecutively so the renderer shows "1. 2. 3.".
 */
export declare function setSelectionBullets(element: PptxElement, kind: ParagraphBulletKind, selection: InlineTextSelection | null, segments?: readonly TextSegment[], options?: ListStyleUpdateOptions): BulletToggleResult;
/**
 * The ribbon button behaviour: pressing Bullets (or Numbering) when every
 * in-scope paragraph is already that kind turns them off; otherwise (none, the
 * other kind, or mixed) it applies that kind to all of them.
 */
export declare function toggleSelectionBullets(element: PptxElement, kind: Exclude<ParagraphBulletKind, 'none'>, selection: InlineTextSelection | null, segments?: readonly TextSegment[], options?: ListStyleUpdateOptions): BulletToggleResult;
//# sourceMappingURL=bullet-toggle-selection.d.ts.map