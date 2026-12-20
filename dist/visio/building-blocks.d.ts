import type { ViewerController } from './controller.js';
export { diagramToolbarProps, diagramMode } from './building-blocks-toolbar.js';
export type { DiagramToolbarProps, DiagramToolbarLabels, DiagramToolbarHostCallbacks, DiagramMode, DiagramToolSummary, } from './building-blocks-toolbar.js';
export { mountDiagramShapes } from './building-blocks-shapes.js';
export { describeDiagramActions } from './building-blocks-actions.js';
export type { DiagramActionFailureCode, DiagramActionId, DiagramActionState, DiagramActions, } from './building-blocks-actions.js';
export { DIAGRAM_DRAW_TOOLS, DIAGRAM_OBJECT_TOOLS, DIAGRAM_TOOLS, type DiagramTool, type DiagramDrawTool, type DiagramObjectTool, } from './diagram-tool.js';
export declare function fitDiagramCanvas(host: HTMLElement, controller: ViewerController, mode?: 'page' | 'width'): void;
/** The existing non-mutating selection inspector, independently mounted. */
export declare function mountDiagramInspector(host: HTMLElement, controller: ViewerController): () => void;
/**
 * The shared drawing engine, without application chrome or file/settings handlers. Moving,
 * inline text, resize, rotate, line end points and the draw tools are the full viewer's own
 * gestures, and all of them stand down unless the controller may edit.
 */
export declare function mountDiagramCanvas(host: HTMLElement, controller: ViewerController): () => void;
