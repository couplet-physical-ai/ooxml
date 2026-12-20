import { type VisioConnectorRoute } from 'ooxml-core/visio';
import type { ViewerController, ViewerState } from './controller.js';
import type { VisioRibbonAction } from './ribbon-action.js';
/**
 * The connector style: Design > Connectors restyles the selected connectors and sets the style
 * of new ones; Insert > Connector sets the style and arms the Connector tool. New connectors are
 * right-angle, as Visio's default dynamic connector.
 */
export declare class ViewerConnectorRoutes {
    #private;
    private readonly root;
    private readonly controller;
    private readonly host;
    constructor(root: ShadowRoot, controller: ViewerController, host: {
        setTool(tool: 'connector'): void;
        edit(run: () => Promise<void>, message: string): void;
        announce(message: string): void;
    });
    get route(): VisioConnectorRoute;
    run(action: Extract<VisioRibbonAction, {
        type: 'connector-route';
    }>): void;
    render(state: ViewerState): void;
}
