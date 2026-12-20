import type { ViewerController, ViewerState } from './controller.js';
import { ViewerInlineText } from './viewer-inline-text.js';
import { ViewerControlHandles } from './viewer-control-handles.js';
import { ViewerLineEndpoints } from './viewer-line-endpoints.js';
import { ViewerPointerGestures } from './viewer-pointer-gestures.js';
import { ViewerResizeHandles } from './viewer-resize-handles.js';
import { ViewerRotationHandle } from './viewer-rotation-handle.js';
import { ShapeDrawTool } from './viewer-draw-tool.js';
import { ViewerTextTool } from './viewer-text-tool.js';
import { ViewerConnectorTool } from './viewer-connector-tool.js';
import type { DiagramTool } from './diagram-tool.js';
export interface CanvasEditingOptions {
    /** Whether the pointer tool is the active one: handles and gestures stand down otherwise. */
    pointerActive(): boolean;
    announce(message: string): void;
    snap?: ConstructorParameters<typeof ViewerPointerGestures>[2]['snap'];
    clearSnap?: ConstructorParameters<typeof ViewerPointerGestures>[2]['clearSnap'];
    /** Dynamic Grid and Guides for resize handles, where the host has them. */
    resizeSnap?: NonNullable<ConstructorParameters<typeof ViewerResizeHandles>[2]['snap']>;
    /**
     * The active tool, present only where the tools live in this wiring (the standalone canvas).
     * The full viewer owns its tools in its commands and leaves this out.
     */
    tool?: () => DiagramTool;
}
/**
 * The editing gestures every canvas shares: moving, inline text, line end points, rotation and
 * resize handles, plus ordinary shape drawing when a draw tool is supplied. The full viewer and
 * the standalone building-block canvas both build their surface from this, so the two behave alike
 * and both stay behind the controller's edit permission.
 */
export declare function createCanvasEditing(viewport: HTMLElement, controller: ViewerController, options: CanvasEditingOptions): {
    pointer: ViewerPointerGestures;
    lineEndpoints: ViewerLineEndpoints;
    controls: ViewerControlHandles;
    rotation: ViewerRotationHandle;
    resize: ViewerResizeHandles;
    edit: ViewerInlineText;
    draw: ShapeDrawTool | undefined;
    text: ViewerTextTool | undefined;
    connector: ViewerConnectorTool | undefined;
    /** Stop any gesture in progress, as when the tool changes or Escape is pressed. */
    cancelTools(): void;
    /** Redraw the selection handles after a state or tool change. */
    renderHandles(state: ViewerState): void;
    render(state: ViewerState): void;
    wire(): () => void;
};
export type CanvasEditing = ReturnType<typeof createCanvasEditing>;
