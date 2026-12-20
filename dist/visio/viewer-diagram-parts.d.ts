import type { ViewerController, ViewerState } from './controller.js';
import type { VisioContainerAction, VisioContainerOptionAction, VisioDiagramPartAction } from './ribbon-action.js';
import { type DiagramPart } from './ribbon-diagram-parts.js';
/**
 * Insert > Container and Callout (and the shape menu's Container): one transaction each, so undo
 * restores the page in one step. Availability follows the selection; core admission decides.
 */
export declare class ViewerDiagramParts {
    #private;
    private readonly root;
    private readonly controller;
    private readonly edit;
    private readonly revealText;
    constructor(root: ShadowRoot, controller: ViewerController, edit: (run: () => Promise<void>, message: string) => void, revealText: () => void);
    reason(state: ViewerState, part: DiagramPart): string | undefined;
    run(action: VisioDiagramPartAction): void;
    /**
     * Container Format > Margins, Automatic Resize and Lock Container: one core option edit. The
     * lock toggle reads the container's stored lock, so it flips whatever the page shows.
     */
    containerOptions(action: VisioContainerOptionAction): void;
    /** Container Format > Fit to Contents, Select Contents and Disband Container. */
    container(command: VisioContainerAction['command']): void;
    render(state: ViewerState): void;
}
