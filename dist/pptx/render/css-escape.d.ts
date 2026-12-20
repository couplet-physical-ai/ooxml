/**
 * css-escape.ts: escape a value for use inside an attribute selector.
 *
 * Element ids and similar keys can come from a file or a collaboration peer,
 * and the escaped text lands both in `querySelector` calls and in `<style>`
 * text. Hex escapes serve both: the CSS parser reads back the original
 * character, the selector cannot be closed early, and the text holds nothing
 * an HTML parser would act on. This is the one escaper for that job.
 *
 * @module render/css-escape
 */
/** Escape `value` for a double-quoted CSS string, as `\3c ` style hex escapes. */
export declare function escapeCssAttributeValue(value: string): string;
/** `[data-element-id="<id>"]`, with the id escaped for the selector. */
export declare function elementIdSelector(id: string): string;
//# sourceMappingURL=css-escape.d.ts.map