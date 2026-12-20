import type { CssStyleMap } from '../index.js';
/**
 * Apply a shared `CssStyleMap` to an element. The shared builders emit a mix
 * of camelCase (`backgroundColor`) and kebab-case (`background-color`) keys;
 * both are normalised to `style.setProperty` calls.
 */
export declare function applyStyleMap(el: HTMLElement | SVGElement, style: CssStyleMap): void;
/** Create an element with an optional class and style map. */
export declare function createEl<K extends keyof HTMLElementTagNameMap>(doc: Document, tag: K, className?: string, style?: CssStyleMap): HTMLElementTagNameMap[K];
/** Create a namespaced SVG element with optional attributes. */
export declare function createSvgEl<K extends keyof SVGElementTagNameMap>(doc: Document, tag: K, attrs?: Record<string, string | number | undefined>): SVGElementTagNameMap[K];
/** Set attributes on an SVG element, skipping undefined values. */
export declare function setSvgAttrs(el: SVGElement, attrs: Record<string, string | number | undefined>): void;
/**
 * Compose two transform strings (either may be empty/undefined). Used to merge
 * the container's rotation/flip transform with style-layer transforms (3D).
 */
export declare function composeTransforms(first: string | number | undefined, second: string | number | undefined): string | undefined;
//# sourceMappingURL=dom.d.ts.map