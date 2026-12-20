export declare const REFERENCE_START_MARKER = "<!-- customization-reference:start -->";
export declare const REFERENCE_END_MARKER = "<!-- customization-reference:end -->";
/** The generated reference, WITHOUT the surrounding markers. */
export declare function buildCustomizationReference(): string;
/**
 * `markdown` with table padding and blank-line runs collapsed, so a check can
 * compare the committed (oxfmt-aligned) docs against the raw generator output.
 */
export declare function normalizeReferenceMarkdown(markdown: string): string;
/** `markdown` with the text between the reference markers replaced. */
export declare function replaceCustomizationReference(markdown: string): string;
//# sourceMappingURL=customization-reference.d.ts.map