import { LEGACY_OFFICE_THEME_TOKENS } from '../../theme.js';
/** Resolve legacy inputs at the actual chrome scope, without declaring inherited legacy defaults. */
export declare function withOfficeThemeCss(css: string, selector: string): string;
/** A legacy override followed by the shared Office token at the point of use. */
export declare function pptxThemeValue(name: keyof typeof LEGACY_OFFICE_THEME_TOKENS): string;
//# sourceMappingURL=office-css.d.ts.map