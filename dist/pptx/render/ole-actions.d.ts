/**
 * ole-actions.ts - framework-agnostic helpers for the OLE download/open UI.
 *
 * Shared by the binding OLE renderers to format the recovered embedded payload
 * size and decide whether its payload can be opened directly in a browser tab
 * (vs download-only). Pure functions, no framework or DOM dependencies.
 *
 * @module shared/render/ole-actions
 */
import type { MediaSurface } from './media-playback.js';
/**
 * Human-readable binary file size (1024-based), e.g. `1 byte`, `0 bytes`,
 * `12 MB`. Returns `undefined` for missing, negative, or non-finite input so
 * callers can simply omit the size when it is unknown.
 */
export declare function formatBytes(bytes?: number): string | undefined;
/**
 * Whether an embedded payload can be opened directly in a browser tab (PDF,
 * raster images, plain text, CSV, JSON) rather than only downloaded. The type
 * is read from the `data:` URL itself, never from the separate MIME field, so
 * a payload whose claimed type disagrees with its URL cannot be opened as
 * markup on the viewer's origin. `openUrlInNewTab` applies the same check.
 */
export { isBrowserOpenableDataUrl } from 'ooxml-core/opc';
/**
 * Whether an OLE element's interactive Download / (browser-openable) Open
 * action bar should render at all.
 *
 * Mirrors {@link import('./media-playback').mediaTransportVisible}'s two
 * non-interactive surfaces: a still of a slide (thumbnail rail, presenter
 * console panes, a slide-transition overlay, an export raster) and the live
 * presentation stage never offer element-level browser chrome, only the
 * editable canvas does. Unlike media transport there is no per-binding
 * "what the canvas already does" divergence to preserve: every binding's own
 * authoring canvas already shows these actions, so the rule reduces to
 * "the editable canvas, and nowhere else".
 *
 * This matters beyond correctness: a slide thumbnail is rendered INSIDE a
 * `<button aria-label="Go to slide N">` in every binding, so an OLE preview's
 * own Download/Open `<button>` rendered there is invalid, un-clickable
 * (nested-interactive-control) markup, not merely an unwanted affordance.
 */
export declare function oleActionsVisible(surface: MediaSurface): boolean;
//# sourceMappingURL=ole-actions.d.ts.map