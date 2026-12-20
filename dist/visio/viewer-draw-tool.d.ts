import type { VisioPage } from 'ooxml-core/visio';
import { type VisioPathTool, type VisioDrawingPoint } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
export { pagePoint } from './viewer-page-point.js';
export { visioNextShapeId as nextShapeId } from 'ooxml-core/visio/ui';
export declare function insertRectangle(controller: ViewerController, page: VisioPage, centre: VisioDrawingPoint, size: {
    width: number;
    height: number;
}): Promise<string>;
/**
 * Quick Style a dropped master gets: variant colour 1 (Accent 1 in every built-in theme's first
 * variant, and in the theme-less Office colours), theme style 4, so drops follow Design > Variants.
 */
export declare const MASTER_QUICK_STYLE: {
    readonly color: 100;
    readonly matrix: 4;
};
export declare function insertLine(controller: ViewerController, page: VisioPage, begin: VisioDrawingPoint, end: VisioDrawingPoint): Promise<string>;
/** Core-backed ordinary shape drawing with one captured creation transaction. */
export declare class ShapeDrawTool {
    #private;
    private readonly controller;
    constructor(viewport: HTMLElement, controller: ViewerController, options: {
        tool(): 'rectangle' | 'ellipse' | 'line' | VisioPathTool | undefined;
        announce(message: string): void;
    });
    get drawing(): boolean;
    cancel(): void;
    render(state: ViewerState): void;
    wire(): () => void;
}
