/**
 * Table Design > Table Styles: PowerPoint's 74 built-in table styles.
 *
 * A pick writes what PowerPoint writes: `a:tblPr/a:tableStyleId` = the style
 * GUID (the style definition itself stays out of `ppt/tableStyles.xml`, as
 * PowerPoint leaves it; the renderer resolves the GUID through the built-in
 * catalogue, so the change shows at once). PowerPoint also CLEARS every
 * cell's direct `a:tcPr` fill and borders while keeping the run formatting:
 * `scripts/capture-data-galleries-com.ps1` applies Table.ApplyStyle(guid) to
 * cells carrying a direct fill, font colour, bold and a border, and the saved
 * cells come back as a bare `<a:tcPr/>` with the `a:rPr` colour/bold intact
 * (with SaveFormatting true, false and omitted alike). The pick does the same,
 * and sets `clearDirectCellFormatting` so the save drops the cleared `a:tcPr`
 * children even when the GUID ends up equal to the file's.
 *
 * @module render/ribbon-galleries/table-styles-gallery
 */
import type { PptxTableData } from 'ooxml-core/pptx';
import type { RibbonGalleryModule } from './gallery-module.js';
/** The table data a pick of `styleId` produces: the GUID plus cleared cell fills/borders. */
export declare function applyTableStyleToData(tableData: PptxTableData, styleId: string): PptxTableData;
export declare const TABLE_STYLES_GALLERY: RibbonGalleryModule;
//# sourceMappingURL=table-styles-gallery.d.ts.map