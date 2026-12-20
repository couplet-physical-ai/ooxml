/**
 * The inspector's table cell formatting (PowerPoint's Table Layout and Table
 * Design cell options: text size, emphasis and alignment, the cell margin and
 * each side's border), as field descriptors every binding draws with its one
 * generic renderer.
 *
 * The descriptors read the selected cell's `PptxTableCellStyle` and write a
 * `Partial<PptxTableCellStyle>` the binding applies to the selected cells
 * through its usual cell route. Lengths are shown in points, as PowerPoint
 * shows them (the model keeps margins and border widths in px). The text and
 * fill colour pickers with their theme grids, and Merge and Split, stay native
 * templates beside them.
 *
 * @module render/inspector/table-cell-fields
 */
import type { PptxTableCellStyle } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
export type TableCellTarget = PptxTableCellStyle | undefined;
export type TableCellSection = InspectorSectionDescriptor<TableCellTarget, Partial<PptxTableCellStyle>>;
/** Size, emphasis and alignment (untitled). */
export declare const TABLE_CELL_TEXT_SECTION: TableCellSection;
/** The cell's four margins (`a:tcPr/@marL` and the others). */
export declare const TABLE_CELL_MARGIN_SECTION: TableCellSection;
/** The cell's text options, its margins, then each side's and diagonal's border. */
export declare const TABLE_CELL_SECTIONS: readonly TableCellSection[];
//# sourceMappingURL=table-cell-fields.d.ts.map