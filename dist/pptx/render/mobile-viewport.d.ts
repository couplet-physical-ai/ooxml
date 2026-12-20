/**
 * mobile-viewport.ts: framework-agnostic viewport / touch / orientation
 * detection shared by the React, Vue, and Angular bindings.
 *
 * These are the pure predicates and feature-detection helpers behind each
 * binding's `useIsMobile` / `IsMobileService`. The reactive wiring (React
 * state, Vue refs, Angular signals) stays in the binding; the breakpoint maths
 * and DOM capability probes live here so all three frameworks switch chrome at
 * exactly the same thresholds.
 *
 * SSR / test safe: every probe feature-detects `window` / `navigator` /
 * `screen` and returns a sensible default when absent.
 */
/** Mobile breakpoint: below this width is considered mobile. */
export declare const MOBILE_BREAKPOINT = 768;
/** Tablet breakpoint: below this width (but >= MOBILE) is tablet. */
export declare const TABLET_BREAKPOINT = 1024;
/**
 * Max viewport height (px) at which a *touch* device is treated as mobile
 * regardless of width. Catches landscape phones (e.g. 915x412), which are wide
 * enough to fall in the "tablet" width band but far too short for the desktop
 * ribbon + side panels, so they need the mobile chrome. Tablets in landscape
 * are taller (~760px+) so they stay on the desktop layout.
 */
export declare const MOBILE_LANDSCAPE_MAX_HEIGHT = 500;
/** Device orientation as reported by the screen / viewport aspect ratio. */
export type DeviceOrientation = 'portrait' | 'landscape';
/**
 * Whether a viewport should use the mobile layout: a narrow viewport, OR a
 * short touch viewport below the tablet width (a landscape phone, which is wide
 * enough to look like a tablet but far too short for the desktop ribbon).
 *
 * @pure: no side effects, fully testable without a DOM.
 */
export declare function isMobileViewport(width: number, height: number, isTouch: boolean): boolean;
/**
 * Whether a width is in the "tablet" band (desktop chrome, 768..1023px wide).
 * Width-only: callers that need the "short landscape phone is mobile, not
 * tablet" carve-out should gate this with `!isMobileViewport(...)` first.
 *
 * @pure
 */
export declare function isTabletViewport(width: number): boolean;
/** The three mutually-exclusive chrome tiers a viewer can render. */
export interface ViewportBreakpoints {
    isMobile: boolean;
    isTablet: boolean;
    isDesktop: boolean;
}
/**
 * Classify a viewport into the mobile/tablet/desktop chrome tiers.
 *
 * The measurement MUST be the browser viewport (`window.innerWidth` /
 * `innerHeight`), never an embedded container's box. A viewer hosted in a
 * narrow sidebar or split pane still has a full desktop pointer and keyboard;
 * measuring its container instead of the viewport made React and Vue swap in
 * the touch-oriented mobile bottom-sheet UI for a mouse-driven desktop host,
 * while Angular, Svelte and Vanilla (already viewport-based) did not. The
 * container itself may still be measured separately for layout/canvas
 * fitting - that is an unrelated concern from chrome selection.
 *
 * @pure
 */
export declare function deriveViewportBreakpoints(width: number, height: number, isTouch: boolean): ViewportBreakpoints;
/** Whether the current runtime reports touch capability. */
export declare function detectTouchDevice(): boolean;
/** Current device orientation from `screen.orientation` or the viewport aspect. */
export declare function detectOrientation(): DeviceOrientation;
/**
 * The window a {@link watchMobileViewport} reads: its size and its resize and
 * orientation events.
 */
export interface MobileViewportWindow {
    readonly innerWidth: number;
    readonly innerHeight: number;
    addEventListener(type: 'resize' | 'orientationchange', listener: () => void): void;
    removeEventListener(type: 'resize' | 'orientationchange', listener: () => void): void;
}
/**
 * Report whether `win` is a mobile viewport ({@link isMobileViewport} on the
 * BROWSER viewport and {@link detectTouchDevice}, the rule React's
 * `useIsMobile`, Vue's and Angular's services apply), now and on every change,
 * for a binding that keeps no reactive viewport state of its own (Svelte's
 * presenter overlays, the vanilla viewer). `onChange` runs once at once, then
 * only when the answer changes. Returns the unsubscribe.
 */
export declare function watchMobileViewport(win: MobileViewportWindow, onChange: (mobile: boolean) => void, isTouch?: () => boolean): () => void;
//# sourceMappingURL=mobile-viewport.d.ts.map