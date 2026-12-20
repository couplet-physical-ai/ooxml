import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `smartArt` elements. Dispatches to the opt-in Three.js
 * renderer (`smartart-3d.ts`) when `context.smartArt3D` is set (see
 * `PptxViewerOptions.smartArt3D`), otherwise renders the flat SVG below.
 */
export declare const renderSmartArtElement: ElementRenderer;
export declare const renderSmartArtSvg: ElementRenderer;
//# sourceMappingURL=smartart.d.ts.map