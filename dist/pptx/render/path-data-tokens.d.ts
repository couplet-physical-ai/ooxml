/**
 * Path data split into its command letters and numbers, shared by the path
 * readers that rewrite or flatten it. A number is `-?` then digits with an
 * optional fraction, or a bare fraction (`.5`), then an optional exponent.
 *
 * The digits that start a number are not inside an optional group: in
 * `(?:\d*\.)?\d+` a search starting in a long run of digits lets the group's
 * run take the rest of it before the dot fails, which code scanning reports as
 * polynomial backtracking (js/polynomial-redos).
 *
 * @module pptx/render/path-data-tokens
 */
/** The command letters and numbers of `d` in order, or `null` when it has none. */
export declare function pathDataTokens(d: string): string[] | null;
//# sourceMappingURL=path-data-tokens.d.ts.map