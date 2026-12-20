import type { VisioChangeShapeTarget } from 'ooxml-core/visio';
import type { ViewerController, ViewerState } from './controller.js';
import { DOCUMENT_MASTER_PREFIX } from './shapes-document.js';
/** What the gallery asks for: a Basic Shapes outline, or `document:<id>` for a master. */
export type ChangeShapeChoice = VisioChangeShapeTarget | `${typeof DOCUMENT_MASTER_PREFIX}${string}`;
/**
 * Home > Change Shape through the core's `change-shape` edit, so undo and redo come from the
 * source-backed history. A shape drawn here takes another Basic Shapes outline; a stencil shape
 * becomes an instance of another master of the Document Stencil, as Visio's Change Shape does.
 * The gallery shows the choices for the selection; locks and formulas are proven by the core.
 */
export declare class ViewerChangeShape {
    #private;
    private readonly root;
    private readonly controller;
    private readonly edit;
    constructor(root: ShadowRoot, controller: ViewerController, edit: (run: () => Promise<void>, message: string) => void);
    run(shape: ChangeShapeChoice): void;
    render(state: ViewerState): void;
}
