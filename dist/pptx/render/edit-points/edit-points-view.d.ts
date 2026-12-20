import type { EditPointsMenuEntry } from './edit-points-menu.js';
import type { EditFrame, EditGeometry, EditNodeRef, EditPointNodeType } from './edit-points-types.js';
/** Colours and on-screen sizes (CSS px at 100% zoom) of the overlay. */
export declare const EDIT_POINTS_STYLE: {
    readonly outlineColor: '#c00000';
    readonly outlineWidth: 1;
    readonly nodeFill: '#000000';
    readonly nodeStroke: '#ffffff';
    readonly selectedNodeFill: '#ffffff';
    readonly selectedNodeStroke: '#000000';
    readonly nodeSize: 8;
    readonly handleFill: '#ffffff';
    readonly handleStroke: '#2f5597';
    readonly handleLineColor: '#2f5597';
    readonly handleSize: 7;
    readonly hitStrokeWidth: 10;
};
/** One vertex square. */
export interface EditPointsNodeView {
    target: string;
    x: number;
    y: number;
    size: number;
    selected: boolean;
    type: EditPointNodeType;
}
/** One Bezier handle square plus the line back to its vertex. */
export interface EditPointsHandleView {
    target: string;
    x: number;
    y: number;
    anchorX: number;
    anchorY: number;
    size: number;
}
/** One segment's hit stroke. */
export interface EditPointsSegmentView {
    target: string;
    d: string;
}
/**
 * The right-click menu. `x`/`y` place it in slide pixels (inside the scaled
 * stage, drawn at `transform: scale(inverseScale)` from its top-left so it
 * stays screen-sized at any zoom); `clientX`/`clientY` are the same spot in
 * viewport pixels for a binding that renders it outside the stage instead.
 */
export interface EditPointsMenuView {
    x: number;
    y: number;
    inverseScale: number;
    clientX: number;
    clientY: number;
    entries: EditPointsMenuEntry[];
}
/** Everything a binding draws for an Edit Points session. */
export interface EditPointsView {
    outlineD: string;
    outlineWidth: number;
    segments: EditPointsSegmentView[];
    nodes: EditPointsNodeView[];
    handles: EditPointsHandleView[];
    hitStrokeWidth: number;
    menu: EditPointsMenuView | null;
}
/** The whole outline in slide space. */
export declare function editGeometryToSlidePath(frame: EditFrame, geometry: EditGeometry): string;
/** Build the descriptor for `geometry` at editor zoom `scale`. */
export declare function buildEditPointsView(frame: EditFrame, geometry: EditGeometry, selected: EditNodeRef | null, scale: number, menu: Omit<EditPointsMenuView, 'inverseScale'> | null): EditPointsView;
//# sourceMappingURL=edit-points-view.d.ts.map