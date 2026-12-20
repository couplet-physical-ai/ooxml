import type { VisioShape } from 'ooxml-core/visio';
import type { RenderResources } from './render-resources.js';
/** URLs are created only from bounded embedded raster bytes, never from document strings. */
export declare function renderImage(shape: VisioShape, resources: RenderResources): SVGGElement | undefined;
