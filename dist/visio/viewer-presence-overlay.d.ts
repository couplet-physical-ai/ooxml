import type { VisioPage } from 'ooxml-core/visio';
import type { RemotePresence } from 'ooxml-core/collab';
import { type VisioPresence } from 'ooxml-core/visio/ui';
export type PeerPresence = RemotePresence<VisioPresence>;
/** Pixels per drawing unit of `svg`, from its screen matrix (96 per inch at 100% as fallback). */
export declare function presenceScale(svg: SVGSVGElement, zoom: number): number;
/**
 * Draws the collaborators on `page` into one `<g data-presence-overlay>` of the page SVG, in
 * drawing units so zoom and pan move it with the drawing; pixel sizes are divided by `scale`.
 * Replaces any previous overlay and removes it when nobody is on the page.
 */
export declare function renderPresenceOverlay(svg: SVGSVGElement, page: VisioPage, peers: readonly PeerPresence[], scale: number): void;
