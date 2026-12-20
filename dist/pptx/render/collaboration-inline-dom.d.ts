import type { PptxElement } from 'ooxml-core/pptx';
import type { CollaborationTextTarget } from './collaboration-text-target.js';
import type { InlineListSeed, InlineTextEditSnapshot } from './inline-list-types.js';
/** Only text model changes revoke a native draft; moving a shape does not. */
export declare function collaborationInlineModelKey(element: PptxElement | undefined): string;
/** Prepare offscreen; never bypass the one-time initializer's ownership guard. */
export declare function prepareCollaborationInlineDom(root: HTMLElement, element: PptxElement, snapshot: InlineTextEditSnapshot): {
    seed: InlineListSeed;
    children: Node[];
} | undefined;
/** Capture the editor's observed identities before a remote repaint. */
export declare function bookmarkCollaborationInlineSelection(root: HTMLElement, seed: InlineListSeed, snapshot: InlineTextEditSnapshot, target: CollaborationTextTarget): ((nextSeed: InlineListSeed, next: InlineTextEditSnapshot) => void) | undefined;
//# sourceMappingURL=collaboration-inline-dom.d.ts.map