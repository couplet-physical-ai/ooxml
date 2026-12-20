/**
 * `audience-display`: the policy that governs a tab opened as a presenter's
 * **audience display** (the second window a presenter puts on the projector).
 *
 * That tab is a mirror of the presenter's screen, not an editor. It is the same
 * viewer application as the presenter's, so without an explicit policy every
 * ordinary "leave the slide show" path (Escape, the exit button, leaving
 * fullscreen, the presenter's end-of-session signal) drops the audience into
 * the full editing chrome: ribbon, thumbnails and inspector, live in front of
 * the room (issue #106).
 *
 * The rule is therefore absolute: **an audience display never returns to edit
 * mode.** When the presenter ends the show the tab closes itself; browsers that
 * refuse `window.close()` (a tab the script did not open, or one the user
 * re-navigated) leave the end-of-slide-show screen up instead.
 *
 * Framework-agnostic: every binding routes its exit paths through
 * {@link mayLeaveSlideShow} and its presenter-exit handler through
 * {@link endAudienceDisplay}.
 *
 * @module render/audience-display
 */
/**
 * Whether a URL hash marks the tab as an audience display.
 *
 * Accepts the bare hash and the `#pptx-audience&nonce=<uuid>` form the
 * presenter opens. Safe to call with `undefined` (non-browser contexts).
 */
export declare function isAudienceDisplayHash(hash: string | undefined): boolean;
/** Whether the current tab is an audience display. False outside a browser. */
export declare function isAudienceDisplayTab(): boolean;
/**
 * Whether a tab may leave the slide show for the editor.
 *
 * Bindings call this from EVERY exit path (Escape, the toolbar's end button,
 * the advance past the end-of-show screen, fullscreen change). An audience
 * display always answers `false`, so its editing chrome is unreachable.
 *
 * @param isAudienceDisplay - Pass the binding's audience-tab check; defaults to
 *        {@link isAudienceDisplayTab} so callers with no state can omit it.
 */
export declare function mayLeaveSlideShow(isAudienceDisplay?: boolean): boolean;
/**
 * Whether this tab may drive the deck from its own input.
 *
 * An audience display mirrors the presenter's screen, so its keyboard, clicks,
 * taps and swipes must not navigate. When they did, a stray key moved the
 * audience off the presenter's slide and the next presenter snapshot yanked it
 * straight back, which reads as the display refusing to turn the page.
 *
 * @param isAudienceDisplay - Pass the binding's audience-tab check; defaults to
 *        {@link isAudienceDisplayTab} so callers with no state can omit it.
 */
export declare function acceptsPresentationInput(isAudienceDisplay?: boolean): boolean;
/**
 * Act on the presenter's `presenter-exit` signal inside an audience tab.
 *
 * Attempts to close the tab. Returns `true` when the binding must raise its
 * end-of-slide-show screen because the tab is still open: `window.close()` is
 * refused for tabs the script did not open, and closing is asynchronous, so the
 * caller always shows the screen and simply never sees it if the tab goes away.
 */
export declare function endAudienceDisplay(win?: Window | undefined): boolean;
/**
 * The slide an audience display should show now, or `null` when it should stay put.
 *
 * The presenter answers the audience tab's `audience-ready` with its current snapshot, which can
 * arrive before the tab has parsed its own copy of the deck. A binding that only followed slide
 * changes in range dropped that first index, so the room saw slide 1 until the presenter moved
 * on. Bindings call this when a snapshot arrives AND when their slide count changes, with the
 * presenter's latest `slideIndex`; it answers the index once it exists in the loaded deck and
 * differs from the slide on screen.
 */
export declare function audienceSlideToFollow(presenterSlideIndex: number, slideCount: number, currentSlideIndex: number): number | null;
//# sourceMappingURL=audience-display.d.ts.map