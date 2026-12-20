import type { PptxElement } from 'ooxml-core/pptx';
import type { YDocLike, YjsFactories } from './collaboration-sync.js';
import type { CollaborationTextSession, CollaborationTextSnapshot } from './collaboration-text-session.js';
import type { InlineTextEditSnapshot } from './inline-list-types.js';
export interface CollaborationInlineSnapshot extends CollaborationTextSnapshot {
    readonly inline: InlineTextEditSnapshot;
}
/** A mounted editor owns this handle, never the document or its provider. */
export interface CollaborationTextTarget extends CollaborationTextSession {
    readMerged: () => CollaborationInlineSnapshot | undefined;
    /** A bookmark follows character identity rather than a mutable numeric offset. */
    bookmark: (index: number, association: number) => () => number | null;
}
/**
 * Bind a native text session to an exact live element. Replacing the element,
 * text, document, or write permission retires it, including reentrant changes
 * made by a host's beforeTransaction listener.
 */
export declare function createCollaborationTextTarget({ doc, factories, slideId, elementId, isWritable, onChange, ownsModel, origin, }: {
    doc: YDocLike;
    factories: YjsFactories;
    slideId: string | undefined;
    elementId: string;
    isWritable: () => boolean;
    /** The caller reads and acknowledges a snapshot only after painting it. */
    onChange?: () => void;
    /** Native controller retires synchronously before explicit model changes reconcile. */
    ownsModel?: (element: PptxElement) => boolean;
    origin?: unknown;
}): CollaborationTextTarget | undefined;
//# sourceMappingURL=collaboration-text-target.d.ts.map