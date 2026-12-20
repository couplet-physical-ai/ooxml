import type { VisioDocument } from 'ooxml-core/visio';
import type { ViewerController } from './controller.js';
/**
 * Live Preview: while the pointer or keyboard rests on a tile of a gallery, the drawing shows the
 * result of picking it, and goes back when the tile is left. The preview is made by firing the
 * same pick the tile would, inside `controller.previewing`, so each gallery's own handler decides
 * what the tile does and nothing is applied: the preview cannot differ from the real thing, and
 * history is never touched. Galleries opt in by setting `preview` on their state.
 */
export declare class ViewerLivePreview {
    #private;
    private readonly root;
    private readonly controller;
    /** Draw `document` in place of the drawing. */
    private readonly show;
    /** Go back to the real drawing. */
    private readonly end;
    enabled: boolean;
    constructor(root: ShadowRoot, controller: ViewerController, 
    /** Draw `document` in place of the drawing. */
    show: (document: VisioDocument) => void, 
    /** Go back to the real drawing. */
    end: () => void);
    wire(): () => void;
    /** Forget any pending or shown preview. */
    stop(): void;
}
