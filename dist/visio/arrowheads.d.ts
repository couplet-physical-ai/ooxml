import { type VisioGeometryEnd, type VisioStyle } from 'ooxml-core/visio';
import type { RenderResources } from './render-resources.js';
/** Native measured arrow subsets with explicit filled-path fallbacks. */
export declare function applyArrowheads(path: SVGPathElement, style: VisioStyle, defs: SVGDefsElement, warnings: Set<string>, resources?: RenderResources, ends?: readonly [VisioGeometryEnd, VisioGeometryEnd]): void;
