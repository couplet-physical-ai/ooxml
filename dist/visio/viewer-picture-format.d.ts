import type { ViewerController, ViewerState } from './controller.js';
import type { VisioPictureAction } from './ribbon-action.js';
/** The picture a single selection names, when it is a picture on the current page. */
export declare function selectedPicture(state: ViewerState): {
    pageId: string;
    shapeId: string;
} | undefined;
/**
 * Picture Format > Adjust and Crop: one core edit per command, on the
 * selected picture. Core admission decides whether the picture can take it.
 */
export declare class ViewerPictureFormat {
    private readonly root;
    private readonly controller;
    private readonly edit;
    constructor(root: ShadowRoot, controller: ViewerController, edit: (run: () => Promise<void>, message: string) => void);
    reason(state: ViewerState): string | undefined;
    private rasterReason;
    run(action: VisioPictureAction): void;
    render(state: ViewerState): void;
}
