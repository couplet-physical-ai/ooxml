import type { InlineListSeed } from './inline-list-types.js';
/**
 * One-time native list seed for DOM-based bindings. Existing shared run styling
 * is reused; the controller paints markers and paragraph spacing externally.
 * Refuses an occupied root or previously bound seed, never replacing live DOM.
 */
export declare function initializeInlineListDom(root: HTMLElement, seed: InlineListSeed): boolean;
//# sourceMappingURL=inline-list-dom.d.ts.map