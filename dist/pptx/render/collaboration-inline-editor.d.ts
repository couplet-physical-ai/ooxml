import type { PptxElement } from 'ooxml-core/pptx';
import type { CollaborationLivePatcher } from './collaboration-live-patch.js';
import type { InlineListController } from './inline-list-controller.js';
import type { InlineTextEditSnapshot } from './inline-list-types.js';
export interface CollaborationInlineEditor extends InlineListController {
    /** Current authoritative text for retirement only; pending Save must use read(). */
    readAccepted(): InlineTextEditSnapshot | undefined;
    /** An explicit model replacement retires ownership before full-deck sync. */
    checkModel(model: PptxElement | undefined): boolean;
    /** Capture a known programmatic DOM mutation, such as trimming before Enter. */
    mutate(range: AbstractRange, apply: () => void): boolean;
}
export interface CollaborationInlineEditorOptions {
    patcher: CollaborationLivePatcher;
    slideId?: string;
    onSnapshot?: (snapshot: InlineTextEditSnapshot) => void;
    onCancel?: () => void;
}
/** Opt-in mounted native editing over the host's exact live text target. */
export declare function attachCollaborationInlineEditor(root: HTMLElement, element: PptxElement, options: CollaborationInlineEditorOptions): CollaborationInlineEditor | undefined;
//# sourceMappingURL=collaboration-inline-editor.d.ts.map