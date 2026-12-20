/**
 * The edit methods of the imperative viewer handle, gated by the viewer's effective edit right.
 *
 * A host `canEdit={false}`, a read-only cloud file, Protected View, a read-only recommendation and
 * `setMode('preview')` all end up as one boolean in each binding. The UI honours it by disabling
 * or hiding commands, but the handle is a second way in: a host (or an AI bridge) calling
 * `addSlide` or `updateElement` on a read-only deck must be refused the same way `addElement` and
 * `updateElements` already refuse. Every binding wraps its handle with {@link gateViewerEdits}, so
 * none can forget one of the methods.
 *
 * @module render/viewer-api-guard
 */
import type { PowerPointViewerAPI, ViewerMode } from '../types.js';
/** The handle methods that change the document and do not check the edit right themselves. */
export declare const GATED_VIEWER_EDIT_METHODS: readonly ['addSlide', 'deleteSlides', 'duplicateSlides', 'moveSlide', 'toggleHideSlides', 'updateElement', 'deleteElements', 'duplicateElement'];
export type GatedViewerEditMethod = (typeof GATED_VIEWER_EDIT_METHODS)[number];
type GatedViewerEditApi = Pick<PowerPointViewerAPI, GatedViewerEditMethod>;
/** A deck with no slides: there is nothing to protect yet. */
export declare function isEmptyDeck(api: Pick<PowerPointViewerAPI, 'getSlideCount'>): boolean;
/**
 * `api` with its edit methods turned into no-ops (`duplicateElement` returns `undefined`) while
 * `canEdit()` is false. `canEdit` is read on every call, so a later editable document restores
 * them without rebuilding the handle. Other members are returned untouched.
 *
 * One exception: `addSlide` still works on a deck with no slides at all, so a host can create the
 * first slide of an empty viewer it opened read-only (host-side deck creation); every other edit,
 * and `addSlide` on a deck that has slides, is refused.
 */
export declare function gateViewerEdits<T extends GatedViewerEditApi & Pick<PowerPointViewerAPI, 'getSlideCount'>>(api: T, canEdit: () => boolean): T;
/**
 * The mode `getMode()` reports: a viewer that may not edit is in `preview`, whatever mode was last
 * requested (`present` and `master` stay as they are).
 */
export declare function resolveReportedViewerMode(mode: ViewerMode, canEdit: boolean): ViewerMode;
export {};
//# sourceMappingURL=viewer-api-guard.d.ts.map