/** The drawing tools a standalone diagram canvas offers; every one needs edit permission. */
export declare const DIAGRAM_DRAW_TOOLS: readonly ['rectangle', 'ellipse', 'line', 'freeform', 'arc', 'pencil'];
export type DiagramDrawTool = (typeof DIAGRAM_DRAW_TOOLS)[number];
/** The text box and connector tools: the full viewer's own, beside the shape drawing tools. */
export declare const DIAGRAM_OBJECT_TOOLS: readonly ['text', 'connector'];
export type DiagramObjectTool = (typeof DIAGRAM_OBJECT_TOOLS)[number];
/** Every non-pointer tool a standalone canvas offers, in toolbar order. */
export declare const DIAGRAM_TOOLS: readonly ["rectangle", "ellipse", "line", "freeform", "arc", "pencil", "text", "connector"];
/** The active canvas tool: the pointer, a drawing tool, the text tool or the connector tool. */
export type DiagramTool = 'pointer' | DiagramDrawTool | DiagramObjectTool;
export declare function isDiagramTool(value: unknown): value is DiagramTool;
