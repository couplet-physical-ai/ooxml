/**
 * table-style-fill.ts  -  resolve and apply table-style section fills / text.
 *
 * Issue #95: the band-style helper previously handled only scheme-colour solid
 * fills. This module resolves the broadened {@link ParsedTableStyleFill}
 * (scheme + explicit sRGB solids, gradients, preset patterns, and `a:noFill`)
 * and the broadened {@link ParsedTableStyleText} (underline, typeface, sRGB
 * font colour) onto a framework-agnostic CSS object.
 *
 * Colour math (tint/shade blending) and gradient/pattern CSS assembly reuse the
 * shared {@link buildGradientCss} / {@link getPatternSvg} helpers so the logic
 * is not hand-rolled per band role.
 */
import type { ParsedTableStyleFill, ParsedTableStyleText, PptxTableCell3D, PptxThemeColorScheme, PptxThemeFontScheme } from 'ooxml-core/pptx';
import type { TableCellCss } from './table-style.js';
/**
 * Resolve a {@link ParsedTableStyleFill} to a concrete CSS hex colour using the
 * supplied colour scheme. Honours a scheme colour first, then an explicit sRGB
 * `color`. Returns `undefined` when neither resolves (e.g. gradient/pattern/no
 * fill, or a scheme key absent from the theme).
 */
export declare function resolveStyleFillColor(fill: ParsedTableStyleFill | undefined, colorScheme: PptxThemeColorScheme | undefined): string | undefined;
/**
 * Apply a {@link ParsedTableStyleFill} onto a {@link TableCellCss} background.
 * Handles no-fill (transparent), gradient, preset pattern, and solid (scheme or
 * sRGB) fills. When the fill is absent or unresolvable, falls back to
 * `fallback` as a solid background colour. Returns `true` when anything was set.
 */
export declare function applyStyleFill(fill: ParsedTableStyleFill | undefined, colorScheme: PptxThemeColorScheme | undefined, css: TableCellCss, fallback?: string): boolean;
/**
 * Resolve a table-style `a:fontRef@idx` collection index to a concrete font
 * family via the theme font scheme. `minor` maps to the body font, `major` to
 * the heading font; `none` (or an absent scheme) resolves to `undefined`.
 */
export declare function resolveFontRefIdx(idx: string | undefined, fontScheme: PptxThemeFontScheme | undefined): string | undefined;
/**
 * Apply text properties from a {@link ParsedTableStyleText} entry into a
 * {@link TableCellCss} object. Returns `true` when any property was set.
 *
 * When `fontScheme` is supplied, a `fontRefIdx` (`minor`/`major`) resolves to
 * the theme body/heading font family; an explicit `fontFace` still wins.
 */
export declare function applyStyleText(text: ParsedTableStyleText | undefined, colorScheme: PptxThemeColorScheme | undefined, css: TableCellCss, fontScheme?: PptxThemeFontScheme): boolean;
/**
 * Build a CSS bevel treatment for a table cell's `a:cell3D` (CT_Cell3D). Uses a
 * pair of inset box-shadows: a light highlight on the lit edges and a dark
 * shadow on the opposite edges, sized from the bevel height/width.
 */
export declare function cell3DBevelCss(cell3D: PptxTableCell3D): TableCellCss;
//# sourceMappingURL=table-style-fill.d.ts.map