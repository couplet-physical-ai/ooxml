/**
 * `css-top-level-split` - split a CSS value at separators that sit outside any
 * parentheses. An `animation` shorthand's easing can be `cubic-bezier(0.2, 0,
 * 0.4, 1)` or `linear(0, 0.1 25%, 1)`, whose nested commas and spaces a plain
 * `split(',')` or `split(/\s+/)` would tear apart.
 *
 * @module render/css-top-level-split
 */
/** Split a comma-separated CSS list (e.g. `animation` tracks) at top level. */
export declare function splitCssList(value: string): string[];
/** Split one CSS list item into its whitespace-separated top-level tokens. */
export declare function splitCssTokens(value: string): string[];
//# sourceMappingURL=css-top-level-split.d.ts.map