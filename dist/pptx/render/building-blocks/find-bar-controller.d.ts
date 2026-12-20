import type { FindReplaceController } from '../controller/find-replace-controller.js';
import type { FindReplaceSessionHost } from '../find-replace-session-actions.js';
import type { BuildingBlockFindReplacePort } from './find-layout.js';
/** The bar's state: the shared find and replace controller's. */
export type FindBarState = ReturnType<FindReplaceController['getSnapshot']>;
export interface FindBarController extends FindReplaceController {
    /** The port the session's `actions.findReplace` is built over (the current values). */
    port(): BuildingBlockFindReplacePort;
}
/** The shared `createFindReplaceController` with the building blocks' port on top. */
export declare function createFindBarController(host: FindReplaceSessionHost): FindBarController;
//# sourceMappingURL=find-bar-controller.d.ts.map