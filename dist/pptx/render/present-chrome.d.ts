/**
 * The slide-show chrome, described once for all five bindings.
 *
 * `presentation-toolbar.ts` already shares the toolbar's BEHAVIOUR (trigger
 * zone, auto-hide delay, colour swatches, counter format). What it never shared
 * is the toolbar's CONTENT, and that is exactly what drifted: React shipped
 * prev / counter / next / elapsed / laser / pen+colour / highlighter+colour /
 * eraser / clear / presenter-view / end, Vue re-labelled half of those from a
 * different i18n namespace, Angular shipped a bottom-LEFT strip of four tools
 * plus a captions button and no navigation at all, and Vanilla and Svelte
 * shipped no show toolbar whatsoever, which on a desktop left a presenter with
 * no visible way to leave the show.
 *
 * So the inventory and the measurements live here, next to `chrome-metrics.ts`
 * which did the same job for the title and status bars, and every binding
 * derives its bar from these constants:
 *
 *   - React, Vue and Angular apply {@link PRESENT_TOOLBAR_CLASSES} (Tailwind).
 *   - Vanilla interpolates {@link PRESENT_TOOLBAR_METRICS} into its CSS-in-TS.
 *   - Svelte reads {@link presentToolbarCssVars} off an inline `style`
 *     attribute, because its scoped `<style>` is compiled and cannot see a
 *     TypeScript value.
 *
 * `present-chrome.test.ts` asserts the Tailwind tokens still encode exactly the
 * numbers below, which is what stops the two representations drifting apart.
 *
 * @module render/present-chrome
 */
/** What a slot in the show toolbar is, structurally. */
export type PresentToolbarControlKind = 
/** Plain action button (navigate, clear, end the show). */
'button'
/** Stateful toggle: an annotation tool or the presenter-view switch. */
 | 'toggle'
/** Narrow caret opening a colour palette for the toggle before it. */
 | 'caret'
/** Read-only "3 / 14" slide counter. */
 | 'counter'
/** Read-only elapsed-time readout. */
 | 'timer'
/** Vertical hairline between groups. */
 | 'divider';
/** One slot in the show toolbar, left to right. */
export interface PresentToolbarControl {
    /** Stable id; also the `data-pptx-present-control` value each binding emits. */
    id: string;
    kind: PresentToolbarControlKind;
    /**
     * i18n key for the accessible name. Dividers have none; the counter's name
     * is its own text.
     */
    labelKey?: string;
    /** Lucide icon name in kebab-case, or `undefined` for text-only slots. */
    icon?: string;
}
/**
 * The show toolbar, in order.
 *
 * The keys are the ones React already renders, so aligning a binding to this
 * list cannot silently rename a control that a parity spec matches by
 * accessible name. Two of the five had picked up near-miss duplicates from
 * other namespaces (`pptx.mobileBar.previousSlide` is "Previous slide", not
 * "Previous Slide"; `pptx.presentationToolbar.clearAnnotations` is "Clear
 * annotations", not "Clear Annotations"), which read identically in a
 * screenshot and differently to a screen reader or a role query.
 */
export declare const PRESENT_TOOLBAR_CONTROLS: readonly PresentToolbarControl[];
/** The toolbar's control ids in render order, for tests and parity specs. */
export declare const PRESENT_TOOLBAR_ORDER: readonly string[];
/**
 * The accessible-name i18n keys, in order, skipping the slots that have none.
 * A parity spec resolves these through the dictionary rather than hard-coding
 * English, so the inventory survives a translation change.
 */
export declare const PRESENT_TOOLBAR_LABEL_KEYS: readonly string[];
/**
 * The slots that fold into the toolbar's More panel on a narrow screen, in order.
 *
 * The whole bar is about 650px wide with a mouse and 750px with touch-sized
 * targets, so on a phone it ran off both edges of the show: the Presenter View
 * and End buttons could not be reached, and focusing one scrolled the show's
 * clipped root sideways. PowerPoint's phone show keeps navigation and the exits
 * on screen and puts the ink tools behind one button, and so does this list:
 * navigation, Presenter View and End stay on the bar, and everything between
 * the navigation and the presenter group opens from More.
 */
export declare const PRESENT_TOOLBAR_COLLAPSIBLE: readonly string[];
/** Show-toolbar measurements, in CSS pixels unless the name says otherwise. */
export declare const PRESENT_TOOLBAR_METRICS: {
    /** Square control edge length (`w-9 h-9`). */
    readonly buttonSize: 36;
    /** Colour-caret width; it shares the button height (`w-7 h-9`). */
    readonly caretWidth: 28;
    /** Overlap pulling a caret against its tool button (`-ml-1`). */
    readonly caretOverlap: 4;
    /** Icon edge length inside a button (`size={18}`). */
    readonly iconSize: 18;
    /** Icon edge length inside a colour caret (`size={12}`). */
    readonly caretIconSize: 12;
    /** Icon edge length beside the elapsed readout (`size={14}`). */
    readonly timerIconSize: 14;
    /** Flex gap between the bar's direct children (`gap-1`). */
    readonly gap: 4;
    /** Horizontal padding on the bar (`px-3`). */
    readonly paddingX: 12;
    /** Vertical padding on the bar (`py-2`). */
    readonly paddingY: 8;
    /** Bar corner radius (`rounded-xl`). */
    readonly radius: 12;
    /** Control corner radius (`rounded-md`). */
    readonly controlRadius: 6;
    /** Bar background (`bg-neutral-900/90`). */
    readonly background: 'rgb(23 23 23 / 90%)';
    /** Bar border colour (`border-white/15`). */
    readonly borderColor: 'rgb(255 255 255 / 15%)';
    /** Divider width (`w-px`). */
    readonly dividerWidth: 1;
    /** Divider height (`h-6`). */
    readonly dividerHeight: 24;
    /** Divider horizontal margin (`mx-1`). */
    readonly dividerMarginX: 4;
    /** Divider colour (`bg-white/20`). */
    readonly dividerColor: 'rgb(255 255 255 / 20%)';
    /** Counter minimum width, so the bar does not jitter as digits change. */
    readonly counterMinWidth: 48;
    /** Counter / timer font size (`text-xs`). */
    readonly fontSize: 12;
    /**
     * Counter / timer line height (`text-xs` is 12px/16px, not 12px/1).
     *
     * Spelled out because the hand-ported bindings reach for `font: 12px/1` and
     * land a 12px-tall readout next to React's 16px one, which shifts the bar's
     * own height and every baseline in it.
     */
    readonly lineHeight: 16;
    /** Gap between the timer icon and its readout (`gap-1.5`). */
    readonly timerGap: 6;
    /** Distance from the bottom of the show surface to the bar (`bottom-6`). */
    readonly bottomOffset: 24;
    /** Stacking order of the bar over the stage (`z-[80]`). */
    readonly zIndex: 80;
    /** Fade duration when the bar auto-hides or returns (`duration-300`). */
    readonly fadeMs: 300;
    /** Colour-palette swatch edge length. */
    readonly swatchSize: 36;
    /** Colour-palette columns (`grid-cols-4`). */
    readonly paletteColumns: 4;
    /** Colour-palette gap (`gap-2`) and padding (`p-3`). */
    readonly paletteGap: 8;
    readonly palettePadding: 12;
    /** Underline marking a tool's current colour (`w-3 h-0.5`). */
    readonly swatchBarWidth: 12;
    readonly swatchBarHeight: 2;
    /**
     * Widest viewport, with a mouse, on which the toolbar folds
     * {@link PRESENT_TOOLBAR_COLLAPSIBLE} into its More panel. The full bar is
     * about 700px wide with Pause, so anything narrower than this cannot hold it with a margin.
     */
    readonly compactMaxWidth: 739;
    /** The same with a coarse pointer, whose 44px targets make the bar about 800px wide. */
    readonly compactMaxWidthCoarse: 847;
};
/**
 * The media query under which the show toolbar is compact (its secondary tools
 * behind More). One query for the shared element and any host that needs to
 * agree with it.
 */
export declare const PRESENT_TOOLBAR_COMPACT_QUERY: string;
/**
 * Tailwind tokens for the show toolbar, applied by React, Vue and Angular.
 *
 * Expressed as whole class strings rather than assembled per call site: three
 * bindings each writing `w-9 h-9 rounded-md ...` by hand is precisely how the
 * caret ended up 18px wide in one of them and 28px in another.
 */
export declare const PRESENT_TOOLBAR_CLASSES: {
    /** The floating bar itself. */
    readonly container: 'flex items-center gap-1 px-3 py-2 rounded-xl bg-neutral-900/90 backdrop-blur-md border border-white/15 shadow-2xl';
    /** The auto-hiding positioner the bar sits in. */
    readonly wrapper: 'absolute bottom-6 left-1/2 -translate-x-1/2 z-[80] transition-opacity duration-300';
    /** Navigation / action button. */
    readonly button: 'flex items-center justify-center w-9 h-9 rounded-md transition-colors text-white/70 hover:text-white hover:bg-white/10 disabled:text-white/20 disabled:cursor-not-allowed';
    /** Annotation-tool toggle, inactive. */
    readonly toggle: 'relative flex items-center justify-center w-9 h-9 rounded-md transition-colors text-white/70 hover:text-white hover:bg-white/10';
    /** Annotation-tool toggle, active. */
    readonly toggleActive: 'relative flex items-center justify-center w-9 h-9 rounded-md transition-colors bg-white/25 text-white';
    /** Colour caret beside a tool toggle. */
    readonly caret: 'flex items-center justify-center w-7 h-9 -ml-1 rounded-r-md transition-colors text-white/50 hover:text-white hover:bg-white/10';
    /** Vertical hairline between groups. */
    readonly divider: 'w-px h-6 bg-white/20 mx-1';
    /** Slide counter. */
    readonly counter: 'text-xs font-mono tabular-nums text-white/80 px-1.5 select-none min-w-[48px] text-center';
    /** Elapsed-time readout. */
    readonly timer: 'flex items-center gap-1.5 text-xs font-mono tabular-nums text-white/60 px-1 select-none';
    /**
     * Colour palette popover.
     *
     * `w-max` is load-bearing. An absolutely positioned grid shrink-to-fits its
     * positioned ancestor, which here is the 64px tool+caret pair, so without it
     * the four 36px swatch columns are squeezed into 50px and overlap each other
     * to the point that a swatch cannot be clicked. React shipped it that way,
     * and the ports faithfully reproduced the defect.
     */
    readonly palette: 'absolute bottom-full left-1/2 -translate-x-1/2 mb-2 p-3 w-max bg-neutral-800 rounded-lg border border-white/20 shadow-xl grid grid-cols-4 gap-2';
    /** One colour swatch inside the palette. */
    readonly swatch: 'w-9 h-9 rounded-full border-2 transition-transform hover:scale-110';
    /** Underline showing a tool's current colour. */
    readonly swatchBar: 'absolute bottom-0.5 left-1/2 -translate-x-1/2 w-3 h-0.5 rounded-full';
};
/**
 * The show-toolbar metrics as CSS custom properties, for the two bindings that
 * cannot read a Tailwind class (Vanilla's CSS-in-TS, Svelte's scoped style).
 */
export declare function presentToolbarCssVars(): Record<string, string>;
/** {@link presentToolbarCssVars} flattened into an inline `style` attribute. */
export declare function presentToolbarStyleAttr(): string;
//# sourceMappingURL=present-chrome.d.ts.map