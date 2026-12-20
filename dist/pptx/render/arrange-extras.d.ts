import type { PptxElement } from 'ooxml-core/pptx';
/** Outline thickness the renderer assumes when the shape declares none. */
export declare const DEFAULT_STROKE_WIDTH = 1;
/**
 * Grouping needs an editable deck, at least two selected elements, and (when
 * the caller can supply it) none of those elements locked against grouping.
 *
 * `selectionGroupable` defaults to `true` so callers that only know the
 * selection count (not yet the elements themselves) keep their previous
 * behaviour; a caller that HAS the selected elements should pass
 * `selectedElements.every((el) => canInteractWithElement(el, 'group'))`.
 */
export declare function canGroupSelection(canEdit: boolean, selectedCount: number, selectionGroupable?: boolean): boolean;
/**
 * Ungrouping needs an editable deck, a selection that IS a group, and that
 * group's own `a:grpSpLocks/@noGrp` allowing it.
 */
export declare function canUngroupSelection(canEdit: boolean, element: PptxElement | null): boolean;
/** An outline width only exists on an element that carries shape properties. */
export declare function canSetStrokeWidth(canEdit: boolean, element: PptxElement | null): boolean;
/** The stroke width to show for a selection, defaulted for a shape without one. */
export declare function strokeWidthOf(element: PptxElement | null): number;
//# sourceMappingURL=arrange-extras.d.ts.map