import { type VisioConnectorRoute, type VisioPage } from 'ooxml-core/visio';
import type { ViewerController, ViewerState } from './controller.js';
/** What an end released at the pointer would glue to. */
export interface ConnectorGlueHit {
    shapeId: string;
    /** A connection point of the shape (point-to-point glue); otherwise the shape itself. */
    point?: number;
    x?: number;
    y?: number;
}
/** A page shape the core can glue to: a visible top-level 2D shape, drawn or from a stencil. */
export declare function connectorGlueTarget(page: VisioPage, element: Element | null): string | undefined;
/**
 * The glue target under a client point: the nearest connection point within a few pixels of it,
 * else the shape under it. Pointer capture retargets events, so the point itself is hit-tested.
 */
export declare function connectorGlueAt(viewport: HTMLElement, page: VisioPage, event: Pick<PointerEvent, 'clientX' | 'clientY' | 'target'>, zoom: number, 
/** The drawing's GlueSettings (Snap & Glue): Glue off glues nothing, and connection points can be left out. */
glue?: number): ConnectorGlueHit | undefined;
/**
 * Home > Tools > Connector (Ctrl+3). A drag draws a dynamic connector in the current route
 * (right-angle by default); ends released on shapes glue to them, ends released on a connection
 * point glue to that point. The shape (and point) under the pointer is highlighted.
 */
export declare class ViewerConnectorTool {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly options;
    constructor(viewport: HTMLElement, controller: ViewerController, options: {
        active(): boolean;
        announce(message: string): void;
        /** Route for new connectors (Design > Connectors, Insert > Connector). */
        route?(): VisioConnectorRoute;
    });
    get drawing(): boolean;
    /** The shape currently highlighted as a glue target, for tests and status text. */
    get target(): string | undefined;
    /** The connection point currently targeted, if any. */
    get targetPoint(): number | undefined;
    cancel(): void;
    render(state: ViewerState): void;
    wire(): () => void;
}
