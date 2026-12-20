import type { PptxElement } from 'ooxml-core/pptx';
import type { InlineListReadResult, InlineTextEditSnapshot } from './inline-list-types.js';
export type InlineListModelChange = {
    kind: 'current';
} | {
    kind: 'retire';
} | {
    kind: 'format';
    snapshot: InlineTextEditSnapshot;
};
/** Observe existing model transactions; this does not create or manage history. */
export declare function createInlineListModelObserver(element: PptxElement): {
    /** Call after supported explicit DOM formatting and before its model transaction. */
    expect(snapshot: InlineTextEditSnapshot): void;
    /** Call on model updates and before pending save; failed format must retire the session. */
    check(model: PptxElement | undefined, read: InlineListReadResult): InlineListModelChange;
};
//# sourceMappingURL=inline-list-model.d.ts.map