import type { PptxElement } from 'ooxml-core/pptx';
import type { InlineTextEditSnapshot } from './inline-list-types.js';
import type { MasterViewDocument, MasterViewTarget, MasterViewWrite } from './master-view.js';
/** The viewer-owned edit session identifies the part to overlay, never just a global element ID. */
export interface PendingInlineTextEdit {
    snapshot: InlineTextEditSnapshot;
    text?: string;
    target: {
        slideId: string;
    } | {
        masterView: MasterViewTarget;
    };
}
/** Overlay a current rich list draft for serialization, without committing editor state. */
export declare function overlayInlineTextSnapshot(elements: readonly PptxElement[], snapshot?: InlineTextEditSnapshot, text?: string | undefined): readonly PptxElement[];
/** Retain the same master/layout/auxiliary ownership rules used by ordinary commits. */
export declare function overlayMasterViewInlineSnapshot(document: MasterViewDocument, target: MasterViewTarget | null | undefined, snapshot?: InlineTextEditSnapshot, text?: string | undefined): MasterViewWrite | null;
//# sourceMappingURL=inline-list-save.d.ts.map