import type { InlineListSeed, InlineTextEditSnapshot } from './inline-list-types.js';
/** Private DOM identity, never copied into an exported editor snapshot. */
export declare function recordInlineListProvenance(seed: InlineListSeed, root: HTMLElement, snapshot: InlineTextEditSnapshot, blocks: readonly Node[], origins: readonly (Node | undefined)[], unchanged: boolean): void;
/** Match only unique, actually retained DOM nodes, never inherited data tokens. */
export declare function readInlineListProvenance(snapshot: InlineTextEditSnapshot, previous?: InlineTextEditSnapshot): {
    paragraphSources: (number | null)[];
    hiddenSources: (number | null)[];
} | undefined;
//# sourceMappingURL=inline-list-provenance.d.ts.map