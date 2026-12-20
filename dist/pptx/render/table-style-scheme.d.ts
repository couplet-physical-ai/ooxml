/**
 * Small table-style resolution helpers kept out of the (already long)
 * `table-style-fill.ts` / `table-style.ts`.
 *
 * @module render/table-style-scheme
 */
import type { ParsedTableStyleEntry, PptxThemeColorScheme } from 'ooxml-core/pptx';
/** Default `p:clrMap` aliases (ECMA-376 19.3.1.6) for scheme keys a clrScheme lacks. */
export declare const SCHEME_ALIASES: Readonly<Record<string, string>>;
/**
 * The hex a table style's scheme key resolves to. The neutral built-in styles
 * ("Light Style 1", "No Style, Table Grid", ...) reference `tx1` / `bg1`,
 * which a theme's clrScheme never carries, so those route through the
 * default clrMap (tx1 = dk1, bg1 = lt1).
 */
export declare function tableSchemeColor(colorScheme: PptxThemeColorScheme, key: string): string | undefined;
/**
 * True when a table style declares any section fill (or a `tblBg`), i.e. it
 * decides every section's paint itself. PowerPoint's built-ins all do, so a
 * missing section there means "no fill", not "use a generic default".
 */
export declare function styleDeclaresFills(entry: ParsedTableStyleEntry | undefined): boolean;
//# sourceMappingURL=table-style-scheme.d.ts.map