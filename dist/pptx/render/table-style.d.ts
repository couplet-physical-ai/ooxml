/**
 * table-style.ts - framework-agnostic table render helpers.
 *
 * A focused port of the React table render helpers that operate on the
 * structured {@link PptxTableData} model (not raw OOXML). The renderer is
 * viewer-first: it consumes the already-parsed cell styles, banding flags,
 * and column widths that `ooxml-core/pptx` produces, and maps them to CSS.
 *
 * Returns plain {@link TableCellCss} objects (no framework `CSSProperties`
 * type) so React, Vue, and Angular can each apply them to their own style
 * binding.
 *
 * Ports of:
 *   - `viewer/utils/table-render-helpers.ts`  → {@link cellStyleToCss}
 *   - `viewer/utils/table-band-style.tsx`     → {@link getTableCellBandStyle}
 *
 * Pattern fills are rendered as tiled inline SVG using {@link getPatternSvg}
 * from `fill-style.ts`, which is already part of the shared barrel.
 * Scheme-colour band resolution uses the optional {@link TableStyleContext}
 * passed to {@link getTableCellBandStyle}.
 */
import type { ParsedTableStyleEntry, ParsedTableStyleMap, PptxTableCellStyle, PptxTableData, PptxThemeColorScheme, PptxThemeFontScheme, PptxThemeFormatScheme } from 'ooxml-core/pptx';
import type { CellBorderPosition } from './table-style-borders.js';
export { resolveStyleDiagonalBorders } from './table-style-borders.js';
export { resolveTableStyleCell3D } from './table-style-cell3d.js';
export { cell3DBevelCss, resolveFontRefIdx } from './table-style-fill.js';
export { cellImageFillCss } from './table-style-image.js';
export type { CellImageFillCss } from './table-style-image.js';
/** A framework-agnostic CSS style object: camelCased property → value. */
export type TableCellCss = Record<string, string | number>;
/**
 * A single styled text run within a table cell.
 *
 * Table cells in the core data model carry only a flat `cell.text` string
 * and a cell-level `cell.style` derived from the first paragraph's first
 * run. Renderers that want finer-grained per-run formatting can attach an
 * optional array of {@link CellTextRun} objects alongside the cell (e.g.
 * as a duck-typed extension).  When present, the renderer should display
 * these runs as styled `<span>` elements instead of the plain text string.
 */
export interface CellTextRun {
    /** Text content of this run. Empty strings are valid (e.g. line breaks). */
    text: string;
    /** Whether this run marks a paragraph break (starts a new block). */
    isParagraphBreak?: boolean;
    /** Whether this run marks an in-paragraph line break. */
    isLineBreak?: boolean;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strikethrough?: boolean;
    /** Hex colour string, e.g. `"#FF0000"`. */
    color?: string;
    /** Font size in points. */
    fontSize?: number;
    /** Font family name. */
    fontFamily?: string;
    /** Run language (`a:rPr/@lang`), such as `ko-KR`. */
    language?: string;
    /** Baseline shift from `a:rPr/@baseline`: positive for superscript, negative for subscript. */
    baseline?: number;
    /** Character spacing from `a:rPr/@spc`, in hundredths of a point. */
    characterSpacing?: number;
    /** Text highlight background colour as a hex string, e.g. `"#FFFF00"`. */
    highlightColor?: string;
    /** Text shadow colour as a CSS colour string, e.g. `"#000000"`. */
    textShadowColor?: string;
    /** Text shadow blur radius in px. */
    textShadowBlur?: number;
    /** Text shadow horizontal offset in px. */
    textShadowOffsetX?: number;
    /** Text shadow vertical offset in px. */
    textShadowOffsetY?: number;
    /**
     * CSS `line-height` for the run's span. Set by `cellParagraphBlocks` on the
     * runs of a paragraph with exact line spacing, as shape text does (see
     * `FIXED_SPACING_RUN_LINE_HEIGHT`).
     */
    lineHeight?: number;
    /** `a:rPr/@cap`: All caps or Small caps (see {@link cellRunContent}). */
    textCaps?: 'all' | 'small';
}
/** A CSS `font-weight` value as a number (`bold` is 700, unset is 400). */
export declare function cssFontWeightNumber(value: string | number | undefined): number;
/** Record whether a resolved cell style is bold, for its runs to read. */
export declare function recordTableCellBold(cellCss: TableCellCss, bold: boolean): void;
/**
 * Convert a {@link CellTextRun}'s per-run formatting to an inline CSS style
 * object suitable for a `<span>` element.
 *
 * @param cellCss - The cell's own resolved style ({@link tableCellCss}), when
 *   the caller has it. A regular run in a weight variant named as its own
 *   family ("DM Sans Light") then renders at that family's weight, relative to
 *   whether the cell is bold; without it the run inherits the cell's weight.
 */
export declare function cellRunStyle(run: CellTextRun, cellCss?: TableCellCss): TableCellCss;
/**
 * Result of resolving an OOXML preset pattern fill to CSS background
 * properties.  When `backgroundImage` is set it is a `url("data:image/svg+xml,…")`
 * string representing the tiled pattern; `backgroundColor` provides the
 * solid background colour behind the pattern.
 */
export interface CellPatternFillCss {
    backgroundImage?: string;
    backgroundColor?: string;
}
/**
 * Resolve a preset pattern fill from a {@link PptxTableCellStyle} to CSS
 * background properties.  Mirrors the pattern-fill branch of the React
 * `cellStyleToCss` but returns the two properties separately so callers
 * can apply them individually (e.g. Vue's `:style` binding).
 *
 * Returns `null` when the cell style carries no pattern fill.
 */
export declare function cellPatternFillCss(style: PptxTableCellStyle): CellPatternFillCss | null;
/**
 * Context for resolving table style section fills and text properties from
 * the PPTX theme's colour scheme.
 *
 * Both fields are optional so callers that don't have the theme wired in yet
 * can omit the context and the function falls back to hardcoded colours.
 */
export interface TableStyleContext {
    /** Parsed table style map (from `ppt/tableStyles.xml`). */
    tableStyleMap?: ParsedTableStyleMap;
    /** Theme colour scheme from the active PPTX theme. */
    colorScheme?: PptxThemeColorScheme;
    /**
     * Theme font scheme from the active PPTX theme. Supplied so a table
     * style's `a:fontRef@idx` (`minor`/`major`) can resolve to a concrete
     * font family. Optional: when absent, `fontRefIdx` is left unresolved.
     */
    fontScheme?: PptxThemeFontScheme;
    /**
     * Theme format scheme (`a:fmtScheme`), so a style's `a:tblBg/a:fillRef`
     * and `a:lnRef` borders ("Themed Style 1/2") resolve to the theme's fill
     * and line styles. Optional: without it those references draw nothing.
     */
    formatScheme?: PptxThemeFormatScheme;
    /**
     * Pre-resolved table style entry for the table currently being painted,
     * avoiding repeated theme-ref resolution on every cell (`null` when the
     * table has no matching style).
     */
    resolvedStyle?: ParsedTableStyleEntry | null;
}
/**
 * Resolve `tableData`'s table style once for an entire table render pass,
 * returning a context whose `resolvedStyle` is reused across every cell.
 */
export declare function resolveTableStyleContext(tableData: PptxTableData | undefined, styleCtx: TableStyleContext | undefined): TableStyleContext;
/**
 * Table-LEVEL CSS: the properties that belong on the `<table>` element rather
 * than on a cell.
 *
 * Currently just `a:tblPr@rtl` (ECMA-376 §21.1.3.15), which lays the table out
 * right-to-left so the first column is drawn on the right. It was parsed and
 * round-tripped but rendered by nobody, so every table in an Arabic or Hebrew
 * deck came out with its columns reversed, and Vanilla's inspector offered a
 * toggle that changed nothing on screen.
 *
 * Also carries the table-cell-context default text size (`PptxTableData.
 * defaultCellFontSize`, resolved from the slide master's `p:otherStyle`,
 * ECMA-376 §19.3.1.42) as a `font-size` declared once on the `<table>`
 * element, the same way each binding already declares `DEFAULT_FONT_FAMILY`
 * there. Ordinary CSS inheritance then supplies it to every cell that has no
 * explicit `a:rPr@sz` of its own (`cellStyleToCss` only ever sets `fontSize`
 * when the cell's parsed style carries one), instead of the browser's own
 * default font size (16px / 12pt) winning by default.
 *
 * Returns an empty object for a plain left-to-right table with no resolved
 * default so a binding can spread it unconditionally.
 */
export declare function tableContainerCss(tableData: PptxTableData | undefined): TableCellCss;
/**
 * The style a table's frame (the element that clips the `<table>`) takes from
 * its table style: the drop shadow "Themed Style 1/2" reference through
 * `a:tblBg/a:effectRef`, drawn on the table's outline. It belongs on the
 * frame, not the `<table>`, because the frame clips its content and would cut
 * the shadow off. Empty for a style without an effect, so a binding can
 * spread it unconditionally.
 */
export declare function tableFrameCss(tableData: PptxTableData | undefined, styleCtx?: TableStyleContext): TableCellCss;
/**
 * Look up the table style entry for a style GUID, trying both the raw value
 * and the braced-upper-case normalisation that OOXML uses.
 *
 * A GUID the deck does not define is not an error: `ppt/tableStyles.xml` only
 * carries the styles a deck CUSTOMISED, and PowerPoint's 74 gallery styles are
 * normally absent from the package altogether. Those fall back to the built-in
 * catalogue, which holds PowerPoint's own definitions expressed in scheme
 * colours so the deck's theme still decides the actual colours. A deck-authored
 * entry always wins over the built-in of the same GUID.
 */
export declare function resolveTableStyleEntry(tableStyleId: string | undefined, tableStyleMap: ParsedTableStyleMap | undefined): ParsedTableStyleEntry | undefined;
/** Map an OOXML `a:prstDash/@val` value to a CSS `border-style` keyword. */
export declare function ooxmlDashToCssBorderStyle(dashVal: string | undefined): string;
/**
 * Convert a structured {@link PptxTableCellStyle} to CSS properties.
 *
 * Mirrors the React `cellStyleToCss`, minus the SVG pattern-fill branch
 * (approximated by its background colour here).
 */
export declare function cellStyleToCss(style?: PptxTableCellStyle): TableCellCss;
/**
 * Diagonal border info derived from a {@link PptxTableCellStyle}, for the SVG
 * overlay drawn inside a cell. Mirrors the React `DiagonalBorderInfo`.
 */
export interface DiagonalBorderInfo {
    diagDownColor?: string;
    diagDownWidth?: number;
    diagUpColor?: string;
    diagUpWidth?: number;
}
/**
 * Extract diagonal-border info from a cell style, or `null` when none.
 *
 * When `styleDiagonals` (diagonals inherited from the table style, e.g. via
 * {@link resolveStyleDiagonalBorders}) is supplied, the two are merged with the
 * per-cell explicit diagonal winning on each axis.
 */
export declare function getDiagonalBorders(style?: PptxTableCellStyle, styleDiagonals?: DiagonalBorderInfo | null): DiagonalBorderInfo | null;
/**
 * Resolve a cell's diagonal borders combining the per-cell explicit diagonals
 * with any inherited from the applicable table-style sections. A one-call
 * convenience for renderers: pass the same {@link TableStyleContext} and cell
 * position used for banding, and per-cell diagonals still take precedence.
 */
export declare function getCellDiagonalBorders(style: PptxTableCellStyle | undefined, tableData: PptxTableData | undefined, pos: CellBorderPosition, styleCtx?: TableStyleContext): DiagonalBorderInfo | null;
/**
 * Banding / header / total-row / first-last-column emphasis for a cell.
 *
 * A port of the React `getTableCellBandStyle` that operates purely on the
 * structured {@link PptxTableData} banding flags. Without the parsed table
 * style map + theme colour scheme (not threaded into the viewer yet) it
 * uses the same hardcoded fallback colours the React renderer falls back to.
 *
 * Returns `undefined` when no banding applies, so callers can treat the
 * result as a lower-priority style layer beneath explicit cell styles.
 */
export declare function getTableCellBandStyle(tableData: PptxTableData | undefined, rowIndex: number, cellIndex: number, rowCount: number, columnCount: number, styleCtx?: TableStyleContext): TableCellCss | undefined;
//# sourceMappingURL=table-style.d.ts.map