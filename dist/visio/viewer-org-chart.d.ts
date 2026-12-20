import { visioOrgDeletePosition } from 'ooxml-core/visio/ui';
import { type ViewerController, type ViewerState } from './controller.js';
import type { VisioOrgChartAction } from './ribbon-action.js';
type Command = VisioOrgChartAction['command'];
/** The org chart position the first selected shape is, on the displayed page. */
export declare function orgChartSelection(state: ViewerState): {
    pageId: string;
    id: string;
} | undefined;
/**
 * The edits that delete the selected shape when it is an org chart position: Delete Position,
 * which removes its connectors and joins its subordinates to its manager. The Delete key uses
 * it for a lone selected position, as Visio's org chart does.
 */
export declare function orgChartDeleteSelection(state: ViewerState): {
    edits: ReturnType<typeof visioOrgDeletePosition>;
    message: string;
} | undefined;
/** The Org Chart tab's controller: one edit batch per command, so undo steps back one command. */
export declare class ViewerOrgChart {
    #private;
    private readonly root;
    private readonly controller;
    private readonly edit;
    constructor(root: ShadowRoot, controller: ViewerController, edit: (run: () => Promise<void>, message: string) => void);
    reason(state: ViewerState, command: Command): string | undefined;
    run(action: VisioOrgChartAction): void;
    render(state: ViewerState): void;
}
export {};
