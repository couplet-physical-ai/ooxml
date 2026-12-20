/**
 * CSS preprocessing for print/export fidelity, shared by every binding's export
 * pipeline. Pure DOM helpers (no framework imports).
 *
 * html2canvas has limited CSS support. These utilities pre-process problematic
 * CSS features before capture:
 *
 * - oklch/oklab/lch/lab/color() colours (handled separately by `canvas-export`)
 * - CSS custom properties (resolved to computed values)
 * - backdrop-filter / mix-blend-mode (replaced with fallbacks)
 * - complex CSS transforms that html2canvas struggles with
 * - modern CSS features (container queries, @layer, etc.)
 *
 * All functions operate on cloned DOM trees (never the live document) and are
 * designed to be called from html2canvas's `onclone` callback.
 */
export { parseBlurValue, flattenBackdropFilter, flattenMixBlendMode, has3dTransform, flatten3dTransform, flatten3dTransforms, removeUnsupportedFeatures, } from './css-preprocessing-flatten.js';
/** Options for CSS preprocessing. */
export interface CssPreprocessingOptions {
    /** Resolve CSS custom properties to computed values. Default: true. */
    resolveCustomProperties?: boolean;
    /** Flatten backdrop-filter to background equivalents. Default: true. */
    flattenBackdropFilter?: boolean;
    /** Replace mix-blend-mode with opacity fallback. Default: true. */
    flattenMixBlendMode?: boolean;
    /** Flatten 3D transforms to 2D equivalents. Default: true. */
    flatten3dTransforms?: boolean;
    /** Remove CSS features unsupported by html2canvas. Default: true. */
    removeUnsupportedFeatures?: boolean;
}
/**
 * Resolve CSS custom properties (var()) to computed values on all
 * elements in the given subtree.
 *
 * html2canvas cannot evaluate var() references, so we resolve them
 * to their computed (concrete) values and set them as inline styles.
 */
export declare function resolveCustomProperties(root: HTMLElement): void;
/**
 * Apply all CSS preprocessing steps to a cloned DOM subtree.
 *
 * This is designed to be called from html2canvas's `onclone` callback,
 * operating on the cloned document rather than the live DOM.
 *
 * @param root    - The root element of the cloned subtree.
 * @param options - Which preprocessing steps to apply.
 */
export declare function preprocessCssForCapture(root: HTMLElement, options?: CssPreprocessingOptions): void;
//# sourceMappingURL=css-preprocessing.d.ts.map