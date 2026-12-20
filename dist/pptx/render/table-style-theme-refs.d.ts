import type { ParsedTableStyleBorder, ParsedTableStyleEntry, PptxThemeColorScheme, PptxThemeFormatScheme } from 'ooxml-core/pptx';
/** True when a border is only an unresolved `a:lnRef`. */
export declare function isLineRefOnly(border: ParsedTableStyleBorder | undefined): boolean;
/**
 * `entry` with its `tblBg` fill reference and `lnRef` borders resolved
 * against `formatScheme` and `colorScheme`. References that cannot be
 * resolved (no format scheme, or no style at that index) are dropped. An
 * entry without references is returned as is.
 *
 * Nothing is cached by entry: the table style editor
 * (`applyTableStyleFieldEdit`) and the `set_table_style_section` tool edit an
 * entry in place, so a copy kept for an entry would go on painting the
 * pre-edit style.
 */
export declare function resolveTableStyleThemeRefs(entry: ParsedTableStyleEntry | undefined, formatScheme: PptxThemeFormatScheme | undefined, colorScheme: PptxThemeColorScheme | undefined): ParsedTableStyleEntry | undefined;
//# sourceMappingURL=table-style-theme-refs.d.ts.map