/**
 * The inspector's table options (PowerPoint's Table Design > Table Style
 * Options, plus the band sizes, the table direction and a uniform cell
 * margin), as field descriptors every binding draws with its one generic
 * renderer.
 *
 * The descriptors read the element's `PptxTableData` and write a
 * `Partial<PptxTableData>` the binding merges into it through its usual table
 * route. The compound table controls (the style preset gallery, the style
 * editor, the structure buttons and the per-cell formatting) stay native
 * templates beside them.
 *
 * @module render/inspector/table-option-fields
 */
import type { PptxTableData } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
export type TableOptionsTarget = PptxTableData | undefined;
export type TableOptionsSection = InspectorSectionDescriptor<TableOptionsTarget, Partial<PptxTableData>>;
/** Table Style Options, the band sizes, the direction and the cell margin (untitled). */
export declare const TABLE_OPTIONS_SECTION: TableOptionsSection;
/** The table options as a section list, what a generic renderer takes. */
export declare const TABLE_OPTIONS_SECTIONS: readonly TableOptionsSection[];
//# sourceMappingURL=table-option-fields.d.ts.map