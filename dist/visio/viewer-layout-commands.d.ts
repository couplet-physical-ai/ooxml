import type { ViewerController, ViewerState } from './controller.js';
import type { VisioLayoutAction } from './ribbon-action.js';
import { ViewerAutoConnect } from './viewer-auto-connect.js';
import { ViewerExplorer } from './viewer-explorer.js';
import { ViewerGuides } from './viewer-guides.js';
import { ViewerLayerAssign } from './viewer-layer-assign.js';
import { ViewerLayerProperties } from './viewer-layer-properties.js';
import { ViewerLayout } from './viewer-layout.js';
import { ViewerPasteSpecial } from './viewer-paste-special.js';
import { ViewerSelectType } from './viewer-select-type.js';
/** Where Help and Show Training lead: the viewer's own guide, not Microsoft's help. */
export declare const VISIO_GUIDE_URL = "https://christophervr.github.io/ooxml/visio/";
export interface LayoutCommandHost {
    root: ShadowRoot;
    viewport: HTMLElement;
    /** The drawing window wrapper holding the rulers. */
    rulers: HTMLElement;
    controller: ViewerController;
    announce(message: string): void;
    /** The command runner shared with the other ribbon commands (status and focus handling). */
    edit(run: () => Promise<void>, message: string): void;
    /** Paste the viewer's own shape clipboard, as Ctrl+V does. */
    pasteShapes(): Promise<void>;
    /** Whether the Pointer tool is the current tool (AutoConnect arrows belong to it). */
    pointerTool(): boolean;
}
/**
 * Arrangement, layout, layers, selection, view aids and help commands: Auto Align & Space,
 * Re-Layout Page and its Layout dialog, Assign to Layer, Layer Properties, Select by Type, Paste Special, Guides,
 * Dynamic Grid, AutoConnect, Drawing Explorer, Help and Show Training.
 */
export declare class ViewerLayoutCommands {
    private readonly host;
    readonly layout: ViewerLayout;
    readonly layers: ViewerLayerAssign;
    readonly layerProperties: ViewerLayerProperties;
    readonly select: ViewerSelectType;
    readonly paste: ViewerPasteSpecial;
    readonly guides: ViewerGuides;
    readonly explorer: ViewerExplorer;
    readonly autoConnect: ViewerAutoConnect;
    constructor(host: LayoutCommandHost);
    run(action: VisioLayoutAction): void;
    wire(): () => void;
    close(): void;
    render(state: ViewerState): void;
}
