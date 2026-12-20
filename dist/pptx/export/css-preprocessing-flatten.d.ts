/**
 * CSS flattening passes for print/export fidelity. These operate on cloned DOM
 * subtrees (never the live document) and are designed to run inside
 * html2canvas's `onclone` callback. Pure DOM helpers (no framework imports),
 * shared by every binding's export pipeline.
 *
 * html2canvas has limited CSS support; each pass below replaces a feature it
 * cannot render with an approximation it can: backdrop-filter, mix-blend-mode,
 * 3D transforms, and assorted unsupported properties.
 */
/**
 * Parse a blur value from a CSS filter string (e.g. "blur(10px)").
 * Returns the pixel value or 0 if not found.
 */
export declare function parseBlurValue(filter: string): number;
/**
 * Replace backdrop-filter with an approximated visual equivalent.
 *
 * html2canvas does not support backdrop-filter at all. For blur effects,
 * we add a semi-transparent background to simulate the frosted-glass
 * appearance. For other backdrop-filter functions, we remove them
 * but preserve any existing background.
 */
export declare function flattenBackdropFilter(root: HTMLElement): void;
/**
 * Replace mix-blend-mode with an opacity approximation.
 *
 * html2canvas does not support mix-blend-mode. We reset it to
 * "normal" and apply a rough opacity adjustment based on the
 * original blend mode to preserve some visual weight.
 */
export declare function flattenMixBlendMode(root: HTMLElement): void;
/**
 * Check whether a CSS transform value contains 3D transform functions.
 * Uses a fresh regex test each time to avoid global regex lastIndex issues.
 */
export declare function has3dTransform(transformValue: string): boolean;
/**
 * Flatten 3D CSS transforms to their 2D equivalents.
 *
 * html2canvas has incomplete support for 3D transforms. We extract
 * the 2D components where possible and discard the Z-axis movements.
 *
 * - `translate3d(x, y, z)` -> `translate(x, y)`
 * - `translateZ(z)` -> removed
 * - `scale3d(x, y, z)` -> `scale(x, y)`
 * - `scaleZ(z)` -> removed
 * - `rotateX(a)` / `rotateY(a)` -> removed (3D rotation)
 * - `perspective(...)` -> removed
 * - `matrix3d(...)` -> uses computed 2D matrix if available
 */
export declare function flatten3dTransform(transformValue: string): string;
/**
 * Walk the cloned DOM and flatten 3D transforms to 2D equivalents.
 */
export declare function flatten3dTransforms(root: HTMLElement): void;
/**
 * Remove CSS features that html2canvas cannot handle at all:
 * - `mask` / `mask-image` (partial support)
 * - `clip-path` with complex shapes (path() partially supported)
 * - `filter` functions beyond basic blur/opacity
 * - `-webkit-text-stroke` (not supported)
 * - `writing-mode: vertical-*` (limited support)
 *
 * This used to also blank `-webkit-box-reflect` (html2canvas cannot rasterise
 * it either), but shape/picture AND text reflections have both moved to a
 * mirrored-sibling DOM node instead (`render/reflection.ts`'s
 * `getReflectionWrapperStyle` / `getTextReflectionWrapperStyle`) - a real
 * element html2canvas rasterises like any other, not a CSS property it has to
 * special-case. Nothing in this codebase emits `-webkit-box-reflect` any more,
 * so the branch was dead; removed rather than left stripping a property
 * nothing sets.
 */
export declare function removeUnsupportedFeatures(root: HTMLElement): void;
//# sourceMappingURL=css-preprocessing-flatten.d.ts.map