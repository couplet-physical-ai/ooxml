/**
 * Which side of a boundary the caret sits on when one text offset belongs to two rendered lines
 * (the end of a wrapped line and the start of the next, across a column or a page). Upstream is the
 * end of the earlier line; downstream is the start of the later one.
 */
export type CaretAffinity = 'upstream' | 'downstream';
/** Lines of a block whose source range holds the offset, in reading order. */
export declare function candidateLines(block: readonly HTMLElement[], offset: number): HTMLElement[];
/** Pick the line a caret at `offset` is drawn on. */
export declare function lineForCaret(block: readonly HTMLElement[], offset: number, affinity: CaretAffinity): HTMLElement | undefined;
/**
 * Affinity a caret placed at `offset` on `line` has: upstream when the offset is the line's end and
 * a later line of the same block starts there, downstream otherwise.
 */
export declare function affinityOnLine(line: HTMLElement, offset: number, block: readonly HTMLElement[]): CaretAffinity;
