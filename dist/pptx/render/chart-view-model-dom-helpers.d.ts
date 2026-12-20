import type { ChartPartRef, ChartSvgDef } from './chart-view-model.js';
/** Set attributes on an SVG element, skipping undefined values. */
export declare function setSvgAttrs(el: Element, attrs: Record<string, string | number | undefined>): void;
/** Create an SVG element in `doc` with the given attributes (undefined values skipped). */
export declare function createSvgEl<K extends keyof SVGElementTagNameMap>(doc: Document, tag: K, attrs?: Record<string, string | number | undefined>): SVGElementTagNameMap[K];
/**
 * One `ChartSvgDef` to its SVG node: a data point's picture-fill
 * `<pattern>`, or a chart gradient (`<linearGradient>` / `<radialGradient>`
 * in bounding-box units, see `chart-gradient-defs.ts`).
 */
export declare function renderPatternDef(doc: Document, input: ChartSvgDef): SVGElement;
/**
 * Append the shared descriptor's tooltip as an SVG `<title>` child, when set.
 * Shared by every mark-primitive branch (rect / path / polyline / circle /
 * line / polygon) so a hover reveals the same value/label text the other four
 * bindings show.
 */
export declare function appendTitle(doc: Document, el: SVGElement, title: string | undefined): void;
/**
 * `data-chart-*` hit-testing attributes for a tagged data-mark primitive.
 * Inert without pointer events; emitted for parity with the other bindings so
 * hosts layering interaction on top can reuse the same shared hit-testing.
 */
export declare function applyPartAttrs(el: SVGElement, part: ChartPartRef | undefined): void;
//# sourceMappingURL=chart-view-model-dom-helpers.d.ts.map