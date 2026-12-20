/**
 * The selection-aware Format pane: which collapsible sections the inspector's
 * Properties tab shows for the current selection, in which order, and which of
 * them start open. Written once here; every binding renders the returned list
 * and puts its existing panels inside the matching section.
 *
 * Section ids are stable (hosts hide and reorder them through
 * `inspector.hiddenSections` / `inspector.sectionOrder`, and bindings tag each
 * section with {@link FORMAT_SECTION_ATTRIBUTE}). Which panels go in which
 * section is recorded in {@link FORMAT_PANEL_SECTIONS} so the five bindings
 * place them the same way.
 *
 * @module render/inspector/format-sections
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** What the Properties tab is formatting. */
export type FormatSelectionCategory = 'slide' | 'text' | 'shape' | 'line' | 'picture' | 'table' | 'chart' | 'smartArt' | 'media' | 'group' | 'object' | 'mixed';
/** Every Format pane section, in the canonical order a mixed selection uses. */
export declare const FORMAT_SECTION_IDS: readonly ['slide', 'font', 'paragraph', 'picture', 'table', 'chart', 'smartArt', 'media', 'object', 'fill', 'outline', 'effects', 'arrange', 'sizePosition', 'altText', 'action'];
export type FormatSectionId = (typeof FORMAT_SECTION_IDS)[number];
/** The attribute a binding puts on each section element (`data-pptx-format-section="fill"`). */
export declare const FORMAT_SECTION_ATTRIBUTE = "data-pptx-format-section";
/** What a binding draws for one section. */
export interface FormatSectionView {
    id: FormatSectionId;
    /** Translation key of the heading. */
    labelKey: string;
    /** Whether the section starts open (before the user toggles it). */
    defaultOpen: boolean;
    /** Line selections only: the Outline section also shows arrowheads. */
    arrowheads?: boolean;
}
/** Host ordering and hiding (from the resolved customization). */
export interface FormatSectionOptions {
    hidden?: Iterable<FormatSectionId>;
    /** Ids to move to the front, in this order; the rest keep their place. */
    order?: readonly FormatSectionId[];
}
/** Whether `element` is drawn as a line (a connector or a `line` preset). */
export declare function isLineFormatElement(element: PptxElement): boolean;
/** The category of one element. */
export declare function formatElementCategory(element: PptxElement): FormatSelectionCategory;
/** The category of a selection: `slide` when empty, `mixed` when the kinds differ. */
export declare function resolveFormatCategory(elements: readonly (PptxElement | null | undefined)[]): FormatSelectionCategory;
/** Whether a shape already carries a Format Shape effect (Effects then starts open). */
export declare function hasFormatShapeEffect(element: PptxElement): boolean;
/**
 * The sections to show for `elements` (empty or nulls: the slide). A
 * multi-selection shows only the sections every element supports, in the
 * category order of a uniform selection (canonical order when mixed), and
 * never Size and position.
 */
export declare function resolveFormatSections(elements: readonly (PptxElement | null | undefined)[], options?: FormatSectionOptions): FormatSectionView[];
//# sourceMappingURL=format-sections.d.ts.map