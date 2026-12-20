import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `table` elements: a real HTML `<table>` built from the
 * structured `PptxTableData` model, mirroring Vue's `TableRenderer.vue`
 * (read-only path; the editing affordances stay in the editor bindings).
 *
 * Covered: `<colgroup>` proportional column widths, per-row heights,
 * rowspan/colspan (cells absorbed by an `hMerge`/`vMerge` are skipped),
 * banded-row / header-row / first-last emphasis plus per-cell fills / borders /
 * alignment / text effects, all through the shared `tableCellCss`
 * cascade, tiled-SVG pattern fills via
 * `cellPatternFillCss`, diagonal cell borders as an SVG overlay, and rich
 * per-run cell text (`CellTextRun[]`) via `cellRunStyle`.
 *
 * Theme colour scheme and parsed table style map values are consumed from the
 * element render context, with shared hardcoded fallbacks when absent.
 */
export declare const renderTableElement: ElementRenderer;
//# sourceMappingURL=table.d.ts.map