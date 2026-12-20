import type { InlineListReadResult, InlineListSeed, InlineTextEditSnapshot } from './inline-list-types.js';
export declare function readInlineListSnapshot(seed: InlineListSeed, root: HTMLElement): InlineListReadResult;
/** Internal connected-editor read; the baseline must be a captured DOM snapshot. */
export declare function readInlineListNativeSnapshot(seed: InlineListSeed, root: HTMLElement, previous?: InlineTextEditSnapshot): (Extract<InlineListReadResult, {
    kind: 'supported';
}> & {
    paragraphSources: (number | null)[];
    hiddenSources: (number | null)[];
}) | Extract<InlineListReadResult, {
    kind: 'unsupported';
}>;
//# sourceMappingURL=inline-list-snapshot.d.ts.map