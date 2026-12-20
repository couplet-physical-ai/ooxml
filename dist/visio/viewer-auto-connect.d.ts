import { type VisioAutoConnectDirection } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
export interface AutoConnectHost {
    /** The viewer's shadow root (a document in tests): the ribbon check box and event scope. */
    root: ShadowRoot | Document;
    viewport: HTMLElement;
    controller: ViewerController;
    announce(message: string): void;
    edit(run: () => Promise<void>, message: string): void;
    /** Arrows belong to the Pointer tool. */
    pointerTool(): boolean;
}
/**
 * View > Visual Aids > AutoConnect, on by default as in Visio. Resting the mouse on a top-level
 * two-dimensional shape with the Pointer tool shows an arrow outside each side. An arrow shows a
 * mini toolbar with the current stencil's first four Quick Shapes: choosing one adds it one gap
 * away in that direction with a connector glued to both shapes, as one undoable step. Clicking
 * the arrow itself connects to the neighbouring shape it points at, or adds the first Quick Shape
 * when there is none. Arrows are a mouse and pen aid: touch and the keyboard never show them.
 */
export declare class ViewerAutoConnect {
    #private;
    private readonly host;
    constructor(host: AutoConnectHost);
    get enabled(): boolean;
    /** The shape whose arrows show, for tests and status text. */
    get source(): string | undefined;
    toggle(): void;
    render(state: ViewerState): void;
    /** Connects in `direction`: to `masterId` as a new shape, else to the neighbour or first Quick Shape. */
    connect(direction: VisioAutoConnectDirection, masterId?: string): void;
    wire(): () => void;
}
