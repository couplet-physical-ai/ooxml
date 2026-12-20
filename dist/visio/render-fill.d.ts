import type { VisioStyle, VisioMatrix } from 'ooxml-core/visio';
import type { RenderResources } from './render-resources.js';
export declare function fillPaint(style: Pick<VisioStyle, 'fill' | 'fillPattern' | 'fillGradient'>, defs: SVGDefsElement, resources: RenderResources, world: VisioMatrix, pageHeight: number): string;
export declare function linePaint(style: VisioStyle, defs: SVGDefsElement, resources: RenderResources, world: VisioMatrix, pageHeight: number, size: readonly [number, number]): string;
