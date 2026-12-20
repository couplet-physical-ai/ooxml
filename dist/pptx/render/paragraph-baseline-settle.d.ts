/** Place every marked paragraph under `root` on the baseline of the font it now paints with. */
export declare function settleBaselines(root?: ParentNode): number;
/**
 * Start watching for loaded fonts and new paragraphs (once per page). Call it
 * when a paragraph was marked pending; it costs nothing before that.
 */
export declare function armBaselineSettle(): void;
//# sourceMappingURL=paragraph-baseline-settle.d.ts.map