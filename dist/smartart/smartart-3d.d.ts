/**
 * Approximate SmartArt 3D in the shared SVG painter (Word and Excel): a shape's bevel is lit with
 * an SVG specular lighting filter from its light rig's direction, its extrusion is drawn as
 * stacked, darkened copies behind the face along the camera's depth direction, and a diagram's
 * spatial camera (a Scene quick style) projects each shape's frame through the fitted scene camera
 * of `ooxml-core/diagram` (an affine map per shape, so perspective is approximated piecewise).
 * Nothing here is a 3D renderer: no hidden-surface removal, no per-pixel material model, no
 * contour, and text is turned with its shape. PowerPoint's lit scene is a separate renderer.
 */
import { type DiagramDrawingShape, type DiagramSceneCamera } from 'ooxml-core/diagram';
/** A shape placed through the diagram camera: the affine map of its frame and the scene around it. */
export interface SmartArt3dPlacement {
    camera: DiagramSceneCamera;
    /** The diagram centre the camera turns about, in layout px. */
    centre: {
        x: number;
        y: number;
    };
    /** `matrix(a b c d e f)` values mapping the shape's own coordinates onto the screen. */
    matrix: readonly number[];
}
/**
 * The affine placement (`matrix` values) of a shape's frame under a camera: the frame's origin,
 * x and y edges are projected and the shape's own coordinates mapped onto them.
 */
export declare function projectedPlacement(camera: DiagramSceneCamera, centre: {
    x: number;
    y: number;
}, frame: {
    x: number;
    y: number;
    width: number;
    height: number;
}, z?: number): number[];
/**
 * Paint a shape's 3D around its already-filled `body` inside `group`. Returns false when the shape
 * carries no 3D the painter can approximate (the caller reports it flattened).
 */
export declare function paintDiagramShape3d(doc: Document, defs: SVGDefsElement, group: SVGGElement, body: SVGElement, shape: DiagramDrawingShape, placement: SmartArt3dPlacement | undefined): boolean;
