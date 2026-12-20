/**
 * Mixed values in a multi-selection Format pane: a field (or a whole section)
 * whose value differs across the selected elements shows a "Mixed" tag
 * instead of pretending the primary element's value applies to all.
 *
 * @module render/inspector/format-section-mixed
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { FormatSectionId } from './format-sections.js';
/** The shared value of a field, or `mixed` when the elements disagree. */
export type FormatFieldValue<V> = {
    mixed: false;
    value: V | undefined;
} | {
    mixed: true;
};
/** Compare `read(element)` across `elements` (structural equality for objects). */
export declare function formatMixedValue<V>(elements: readonly PptxElement[], read: (element: PptxElement) => V | undefined): FormatFieldValue<V>;
/** Whether a multi-selection disagrees on what `section` edits (always false for one element). */
export declare function isFormatSectionMixed(elements: readonly PptxElement[], section: FormatSectionId): boolean;
/**
 * The selection the Format pane formats: the primary element first, then the
 * other selected ids found in `elements` (the active slide's, or the edited
 * layout's). Empty when nothing is selected.
 */
export declare function formatSelectionElements(primary: PptxElement | null | undefined, ids: readonly string[] | undefined, elements: readonly PptxElement[] | undefined): PptxElement[];
//# sourceMappingURL=format-section-mixed.d.ts.map