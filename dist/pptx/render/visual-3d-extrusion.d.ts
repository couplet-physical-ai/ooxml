/**
 * CSS 3D extrusion side-panel data (framework-agnostic).
 *
 * Generates the geometry/CSS for rendering real depth on an extruded shape by
 * positioning panel `<div>`s along its sides in 3D space, plus a `translateZ`
 * for the front face and a camera-aware material overlay gradient. Moved here
 * from React's `shape-visual-3d.ts` (`build3DExtrusionData`) so every binding
 * shares the math; the style objects use a framework-neutral CSS map
 * ({@link Extrusion3dCss}) instead of `React.CSSProperties`, which each binding
 * casts to its own style type.
 *
 * @module render/visual-3d-extrusion
 */
import type { Scene3dParams } from './visual-3d-camera.js';
/** Shape 3D extrusion/material parameters consumed by the panel builder. */
export interface Shape3dExtrusionParams {
    extrusionHeight?: number;
    extrusionColor?: string;
    presetMaterial?: string;
}
/**
 * Framework-neutral CSS style object  -  a plain string/number map. Bindings cast
 * it to their own style type (`React.CSSProperties`, Vue `CSSProperties`, …).
 */
export type Extrusion3dCss = Record<string, string | number>;
/**
 * Describes one side face (panel) of a CSS 3D extrusion.
 * Each panel is a div positioned using CSS 3D transforms to form
 * the sides of the extruded shape.
 */
export interface ExtrusionPanel {
    /** Which side of the shape this panel represents. */
    side: 'top' | 'bottom' | 'left' | 'right';
    /** CSS styles for the panel (transform, width, height, background, etc.). */
    style: Extrusion3dCss;
}
/** Complete data for rendering a CSS 3D extrusion effect. */
export interface Extrusion3DData {
    /** Whether extrusion should be rendered (has depth and is valid). */
    hasExtrusion: boolean;
    /** Styles to apply to the outer wrapper that establishes the 3D context. */
    wrapperStyle: Extrusion3dCss;
    /** Styles to apply to the front face (the original shape content). */
    frontFaceStyle: Extrusion3dCss;
    /** Side panels that form the extrusion depth. */
    panels: ExtrusionPanel[];
    /** Material gradient overlay for front face (CSS backgroundImage). */
    materialOverlay?: string;
}
/**
 * Build complete 3D extrusion data for rendering side face panels.
 *
 * This generates CSS 3D transform data that creates real depth by positioning
 * div elements along the sides of the shape in 3D space. The front face is
 * translated forward by half the extrusion depth, and side panels connect
 * the front face to the back face.
 *
 * @param shape3d - Shape 3D extrusion/bevel properties.
 * @param scene3d - Scene camera/lighting properties.
 * @param fillColor - The resolved fill colour of the shape (hex string).
 * @param elementWidth - Width of the shape element in pixels.
 * @param elementHeight - Height of the shape element in pixels.
 * @returns Extrusion data including wrapper styles, front face styles, and panels.
 */
export declare function build3DExtrusionData(shape3d: Shape3dExtrusionParams | undefined, scene3d: Scene3dParams | undefined, fillColor: string | undefined, elementWidth: number, elementHeight: number): Extrusion3DData;
//# sourceMappingURL=visual-3d-extrusion.d.ts.map