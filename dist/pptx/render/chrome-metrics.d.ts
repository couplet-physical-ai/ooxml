/**
 * The app chrome's measurements, as plain values.
 *
 * `TITLE_BAR_CLASSES` (see `./title-bar`) already pins the title bar's look,
 * but it pins it as Tailwind class strings. Only React, Vue and Angular can
 * consume those: the Vanilla binding builds its stylesheet as a CSS-in-TS
 * template and the Svelte binding writes a scoped `<style>` block, and neither
 * can read a utility class. So both hand-ported the same look by eye, and both
 * drifted (a 34px bar, a `#d24726` logo, a knob resting 16px along its track).
 *
 * These constants are that same design, expressed as numbers a stylesheet can
 * actually interpolate, so all five bindings derive the chrome from one source.
 * `chrome-metrics.test.ts` asserts the Tailwind tokens still encode exactly
 * these values, which is what stops the two representations drifting apart.
 *
 * @module render/chrome-metrics
 */
/** Title-bar measurements, in CSS pixels unless the name says otherwise. */
export declare const TITLE_BAR_METRICS: {
    /** Row height (`h-9`). */
    readonly height: 36;
    /** Flex gap between the row's direct children (`gap-1`). */
    readonly gap: 4;
    /** Horizontal padding on the row (`px-2`). */
    readonly paddingX: 8;
    /** Base font size for the row (`text-[11px]`). */
    readonly fontSize: 11;
    /** Square app mark edge length (`w-5 h-5`). */
    readonly logoSize: 20;
    /** App mark font size (`text-[10px]`). */
    readonly logoFontSize: 10;
    /** App mark background (`bg-[#c43e1c]`), PowerPoint's brand red. */
    readonly logoBackground: '#c43e1c';
    /** App mark corner radius (`rounded-sm`). */
    readonly logoRadius: 3;
    /** AutoSave switch track width (`w-7`). */
    readonly switchTrackWidth: 28;
    /** AutoSave switch track height (`h-3.5`). */
    readonly switchTrackHeight: 14;
    /** AutoSave knob edge length (`w-2.5 h-2.5`). */
    readonly switchKnobSize: 10;
    /** Knob offset from the track's left edge when off (`translate-x-0.5`). */
    readonly switchKnobOffsetOff: 2;
    /** Knob offset from the track's left edge when on (`translate-x-[15px]`). */
    readonly switchKnobOffsetOn: 15;
    /** File-name font size (`text-[12px]`). */
    readonly fileNameFontSize: 12;
    /** File-name font weight (`font-medium`). */
    readonly fileNameFontWeight: 500;
    /** Vertical rule between chrome groups (`h-4`). */
    readonly separatorHeight: 16;
};
/**
 * Status-bar measurements.
 *
 * Unlike the title bar the status bar has never had a shared class token, so
 * every binding sized it from its own content box and two of the five landed
 * 2px short. Pinning the height here (and applying {@link STATUS_BAR_CLASSES}
 * in the Tailwind bindings) makes the number authoritative rather than
 * emergent, so a future padding change cannot silently resize one binding.
 */
export declare const STATUS_BAR_METRICS: {
    /** Total row height including the top border. */
    readonly height: 29;
};
/**
 * Tailwind token for the status-bar row, applied by React, Vue and Angular.
 *
 * A floor rather than a fixed height: the row must still grow if a host's font
 * stack makes its content taller, exactly as it did before this was pinned.
 */
export declare const STATUS_BAR_CLASSES: {
    readonly container: 'min-h-[29px]';
};
/**
 * Compatibility-toast stack measurements.
 *
 * The stack sits in the bottom-right corner of the viewer chrome, ABOVE the
 * status bar: anchored to the viewer root with a bottom inset of the status
 * bar's height plus a margin. Every binding first anchored it `bottom: 12px`
 * of whatever box happened to contain it, and in React that box included the
 * status bar, so a single toast covered the "Slide show" button (the e2e
 * parity suite could not start a show while a warning was up).
 */
export declare const COMPAT_TOAST_METRICS: {
    /** Distance from the viewer's right edge (`right-3`). */
    readonly insetRight: 12;
    /** Clearance between the stack and the status bar's top edge (`bottom-3`). */
    readonly marginAboveStatusBar: 12;
    /** Stack width (`w-80`). */
    readonly width: 320;
    /** Vertical gap between stacked toasts (`gap-2`). */
    readonly gap: 8;
    /** Stacking order: above the canvas and inspector, below dialogs. */
    readonly zIndex: 40;
};
/**
 * Default width of the right-docked format/inspector panel (`w-72`), used by
 * the four bindings whose panel is a fixed size rather than user-resizable
 * (React's is resizable and threads its OWN live width instead; see
 * {@link compatToastStackStyle}'s `extraRightInset` parameter).
 */
export declare const INSPECTOR_PANEL_DEFAULT_WIDTH = 288;
/**
 * Inline style for the toast stack, positioned relative to the viewer root
 * (which must establish a containing block, as it already does in every
 * binding for the dialogs). Numbers are stringified with units so the record
 * can be spread straight onto a style object or joined into a `style`
 * attribute.
 *
 * `extraRightInset` (default 0) adds to the base `right` inset. The stack is
 * anchored to the viewer ROOT's right edge, which is the full chrome width,
 * INCLUDING the right-docked format/inspector (or AI chat) panel when one is
 * open: with `extraRightInset` at its default of 0, the stack's `right: 12px`
 * lands 12px from the viewer's true right edge, which is UNDER that panel,
 * not clear of it, so it renders on top of (and visually collides with) the
 * panel's own content instead of floating over the canvas. Pass that panel's
 * current width here (0 when no such panel is open) so the stack clears it.
 *
 * `extraBottomInset` (default 0) adds to the base `bottom` inset, which
 * otherwise only clears the status bar. All five bindings also render a
 * collapsed "Speaker notes" strip (and, expanded, a notes pane) BETWEEN the
 * canvas and the status bar, in the same viewer-root containing block the
 * stack is anchored to, so a plain status-bar-height `bottom` still leaves
 * the stack sitting UNDER that strip (measured: Angular's toast box at y
 * 877-959 overlapped its notes bar at 918-971). That strip's height differs
 * per binding and grows when the notes pane is expanded, so it cannot be a
 * fixed constant here: pass the strip's live measured height (0 when it is
 * not rendered, e.g. presentation mode or mobile, where it is either absent
 * or an overlay that does not sit between the canvas and the status bar).
 */
export declare function compatToastStackStyle(extraRightInset?: number, extraBottomInset?: number): Record<string, string>;
/** {@link compatToastStackStyle} flattened into an inline `style` attribute value. */
export declare function compatToastStackStyleAttr(extraRightInset?: number, extraBottomInset?: number): string;
/**
 * The `ppaction://program` ("Run program") notice stack shown during a
 * RUNNING show.
 *
 * Deliberately not {@link compatToastStackStyle}: that stack is positioned
 * `absolute` relative to the viewer root and inset above the status bar,
 * neither of which exists once the show's full-viewport stage is up, so a
 * notice placed with it rendered UNDER the stage in React (the Copy button
 * was visible but the stage intercepted every click). This one is `fixed`,
 * bottom-right, safe-area aware, and stacks above every piece of show chrome
 * (edge-navigation buttons, close button, subtitle bar) so the presenter can
 * always reach Copy. `pointerEvents: none` on the stack itself keeps its
 * empty margins from swallowing click-to-advance; each notice re-enables
 * pointer events on its own card.
 */
export declare const RUN_PROGRAM_NOTICE_METRICS: {
    /** Clearance from the viewport's safe-area edges. */
    readonly inset: '0.5rem';
    /** Card width, matching the compatibility-toast stack. */
    readonly width: 320;
    /** Vertical gap between stacked notices. */
    readonly gap: '0.5rem';
    /** Above the show's own overlay chrome (whose highest control sits at 10002). */
    readonly zIndex: 10003;
};
/** Inline style for the run-program notice stack (see {@link RUN_PROGRAM_NOTICE_METRICS}). */
export declare function runProgramNoticeStackStyle(): Record<string, string>;
/** {@link runProgramNoticeStackStyle} flattened into an inline `style` attribute value. */
export declare function runProgramNoticeStackStyleAttr(): string;
/**
 * The title-bar metrics as CSS custom properties.
 *
 * Vanilla interpolates numbers straight into its CSS-in-TS, but Svelte's
 * scoped `<style>` is compiled ahead of time and cannot see a TypeScript
 * value, so it reads these variables off an inline `style` attribute instead.
 * Both paths therefore end at the same constants.
 */
export declare function titleBarCssVars(): Record<string, string>;
/** {@link titleBarCssVars} flattened into an inline `style` attribute value. */
export declare function titleBarStyleAttr(): string;
//# sourceMappingURL=chrome-metrics.d.ts.map