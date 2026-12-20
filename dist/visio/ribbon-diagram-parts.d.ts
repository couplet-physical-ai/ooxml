import { type VisioCalloutStyle, type VisioContainerStyle } from 'ooxml-core/visio';
import type { OfficeGalleryState, OfficeUiGallery } from '../ribbon/gallery.js';
export type DiagramPart = 'container' | 'callout';
export declare const CONTAINER_STYLE_NAMES: Record<VisioContainerStyle, string>;
export declare const CALLOUT_STYLE_NAMES: Record<VisioCalloutStyle, string>;
/** Gallery state for a diagram part; `reason` disables every tile and names why. */
export declare function diagramPartState(part: DiagramPart, reason: string | undefined, lists?: boolean): OfficeGalleryState;
/**
 * Insert > Diagram Parts > Container or Callout: the shared `office-ui-gallery` of styles. A pick
 * raises `{ type: 'diagram-part', ... }`; the viewer keeps it enabled per selection.
 */
export declare function diagramPartGallery(doc: Document, part: DiagramPart): OfficeUiGallery;
/** Enable the gallery, or disable it with the reason as its tooltip. */
export declare function syncDiagramPart(gallery: OfficeUiGallery, part: DiagramPart, reason: string | undefined, lists?: boolean): void;
