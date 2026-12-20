import type { VisioEdit } from 'ooxml-core/visio';
import { type VisioSwimlaneInfo } from 'ooxml-core/visio/ui';
import type { VisioPage } from 'ooxml-core/visio';
import { type ViewerController, type ViewerState } from './controller.js';
import type { VisioSwimlaneAction } from './ribbon-action.js';
type Command = VisioSwimlaneAction['command'];
/** The flowchart the first selected shape belongs to, and the lane it is (or sits in). */
export declare function swimlaneSelection(state: ViewerState): {
    info: VisioSwimlaneInfo;
    pageId: string;
    lane?: string;
    isLane: boolean;
} | undefined;
/**
 * A resize drag on a flowchart's lane or frame. null: the selection is not part of a flowchart,
 * so the ordinary resize applies. undefined: refused (the frame follows its lanes). Otherwise
 * the lane edit that stacks the other lanes and carries their shapes.
 */
export declare function swimlaneResizeEdits(page: VisioPage, shapeIds: readonly string[], frame: {
    width: number;
    height: number;
}): VisioEdit[] | null | undefined;
/** The tab's controllers: one or two core edits per command, so undo steps back one command. */
export declare class ViewerSwimlanes {
    #private;
    private readonly root;
    private readonly controller;
    private readonly edit;
    constructor(root: ShadowRoot, controller: ViewerController, edit: (run: () => Promise<void>, message: string) => void);
    reason(state: ViewerState, command: Command): string | undefined;
    run(action: VisioSwimlaneAction): void;
    render(state: ViewerState): void;
}
export {};
