/** The slide stage inside a viewport: the region every binding marks as the slide. */
export declare const VIEWPORT_STAGE_SELECTOR = "[aria-roledescription=\"slide\"]";
/** Pointer travel, in CSS pixels, before a plain drag in a read-only view starts panning. */
export declare const DRAG_PAN_THRESHOLD_PX = 4;
/** The part of a `DOMRect` the anchoring maths reads. */
export interface ViewportRect {
    left: number;
    top: number;
    width: number;
    height: number;
}
/** A point of the slide pinned to a point of the screen while the zoom changes. */
export interface ZoomAnchor {
    /** Horizontal position on the slide, as a fraction of its width. */
    fx: number;
    /** Vertical position on the slide, as a fraction of its height. */
    fy: number;
    /** Client X the slide point should end up under. */
    clientX: number;
    /** Client Y the slide point should end up under. */
    clientY: number;
}
/**
 * Where a client point is on the slide, as fractions of the slide's size.
 * Null while the slide has no size (not laid out yet).
 */
export declare function zoomAnchorAt(stage: ViewportRect, clientX: number, clientY: number): ZoomAnchor | null;
/**
 * The viewport scroll offsets that put an anchored slide point back under its
 * client point, given where the slide is laid out now (after the zoom).
 *
 * The result can be negative or past the scroll range when the slide is
 * smaller than the viewport and centred in it; assigning it to `scrollLeft` /
 * `scrollTop` clamps it, which is the closest the viewport can get.
 */
export declare function anchoredScrollPosition(scroll: {
    left: number;
    top: number;
}, stage: ViewportRect, anchor: ZoomAnchor): {
    left: number;
    top: number;
};
/** True when the viewport's content is larger than the viewport on either axis. */
export declare function viewportCanPan(viewport: Pick<HTMLElement, 'scrollWidth' | 'scrollHeight' | 'clientWidth' | 'clientHeight'>): boolean;
/**
 * Scroll a viewport to where a newly shown slide starts: its top-left corner.
 *
 * Every binding calls this when it shows another slide, and only then. The
 * zoom belongs to the window, as in PowerPoint's Normal view, so it is kept;
 * the scroll position was chosen for the previous slide's content and says
 * nothing about the next one's. Top-left rather than centred because that is
 * where a slide's content starts in reading order (its title, in most
 * layouts), and because it needs no layout: a centred position depends on the
 * scroll range at the new slide's size, which may not be laid out yet when the
 * binding reacts. When nothing overflows the viewport there is nothing to
 * scroll and this changes nothing.
 */
export declare function resetViewportScroll(viewport: Pick<HTMLElement, 'scrollLeft' | 'scrollTop'>): void;
/**
 * Whether a key press comes from an element that uses Space itself (text entry,
 * buttons, links). Reads the event's real target, `composedPath()[0]`: at a
 * document listener a control inside an open shadow root (the status bar's zoom
 * buttons) is otherwise retargeted to its host element and looks like nothing.
 */
export declare function eventOwnsSpaceKey(event: Event): boolean;
/** Whether the focused element uses Space itself (text entry, buttons, links). */
export declare function targetOwnsSpaceKey(target: EventTarget | null): boolean;
export interface ViewportNavigationOptions {
    /** The user's zoom factor (1 = fit), read live so a burst of wheel events compounds. */
    getZoom(): number;
    /** Apply a user zoom factor; the binding's zoom store clamps it to its range. */
    setZoom(zoom: number): void;
    /**
     * True when a plain primary-button drag has nothing else to do and should
     * pan, such as a read-only view. Defaults to false: in an editor a plain
     * drag selects.
     */
    dragPans?(): boolean;
    /** False while the viewport must leave the wheel and pointer alone. Defaults to true. */
    isActive?(): boolean;
    /** Frame scheduler; defaults to the viewport window's `requestAnimationFrame`. */
    requestFrame?(callback: () => void): number;
    /** Cancels a frame from {@link ViewportNavigationOptions.requestFrame}. */
    cancelFrame?(handle: number): void;
    /** Millisecond clock for telling gestures apart; defaults to `performance.now()`. */
    now?(): number;
}
/**
 * Zoom at the pointer and pan by dragging in one slide viewport. Returns the
 * detach function.
 */
export declare function attachViewportNavigation(viewport: HTMLElement, options: ViewportNavigationOptions): () => void;
//# sourceMappingURL=viewport-navigation.d.ts.map