/**
 * PowerPoint-accurate slide-show keyboard map.
 *
 * Single source of truth for what a key press does while a slide show is
 * running, shared by every binding so React / Vue / Angular / Svelte / Vanilla
 * cannot drift apart. Modelled on Microsoft's published shortcut list for
 * "Use keyboard shortcuts to deliver your presentation":
 *
 *   next      N, Enter, Page Down, Right, Down, Spacebar
 *   previous  P, Page Up, Left, Up, Backspace
 *   goto      type a slide number, then Enter
 *   first     Home                      last       End
 *   black     B or `.`                  white      W or `,`
 *   laser     Ctrl+L                    pen        Ctrl+P
 *   arrow     Ctrl+A                    eraser     Ctrl+E
 *   erase-all E                         ink markup Ctrl+M
 *   hide UI   Ctrl+H                    all slides Ctrl+S
 *   subtitles J                         menu       Shift+F10
 *   pause     S (pause or resume a show that advances on its timings)
 *   end       Esc, `-`, or Command+Period (macOS)
 *
 * Note the deliberate collisions with editor shortcuts: during a show `Ctrl+S`
 * is "All Slides", not save, and `Ctrl+A` is "arrow pointer", not select-all.
 * That is PowerPoint's behaviour and callers should not re-add editor handling
 * on top.
 */
/** A logical slide-show command produced by a key press. */
export type PresentationKeyAction = {
    action: 'next';
} | {
    action: 'previous';
} | {
    action: 'first';
} | {
    action: 'last';
}
/** Jump to a 1-based slide number the user typed before pressing Enter. */
 | {
    action: 'goto';
    slideNumber: number;
} | {
    action: 'end';
} | {
    action: 'toggleBlackScreen';
} | {
    action: 'toggleWhiteScreen';
} | {
    action: 'pointerTool';
    tool: 'laser' | 'pen' | 'arrow' | 'eraser';
} | {
    action: 'eraseAnnotations';
} | {
    action: 'toggleInkMarkup';
} | {
    action: 'toggleChrome';
} | {
    action: 'showAllSlides';
}
/** Live captions / subtitles on or off (PowerPoint's bare `J`). */
 | {
    action: 'toggleSubtitles';
}
/** Pause or resume the timed advance (PowerPoint's bare `S`). */
 | {
    action: 'toggleAutoAdvance';
} | {
    action: 'contextMenu';
}
/** The key was consumed to build a pending slide number (no visible effect yet). */
 | {
    action: 'buffering';
    buffer: string;
} | {
    action: 'none';
};
/** Keyboard event shape consumed by {@link mapPresentationKey}. */
export interface PresentationKeyInput {
    key: string;
    ctrlKey?: boolean;
    metaKey?: boolean;
    shiftKey?: boolean;
    altKey?: boolean;
}
/**
 * Mutable digit buffer backing PowerPoint's "type a slide number, then Enter"
 * jump. Callers keep one instance per running show and pass it on every key.
 */
export interface PresentationKeyBuffer {
    digits: string;
}
/** A fresh, empty digit buffer. */
export declare function createPresentationKeyBuffer(): PresentationKeyBuffer;
/**
 * Map one key press to a slide-show action.
 *
 * `buffer` is mutated in place to track a partially typed slide number. Pass
 * the same buffer for the lifetime of the show; {@link createPresentationKeyBuffer}
 * makes one. Digits return `buffering` so callers can show the pending number;
 * the following Enter resolves to `goto`.
 */
export declare function mapPresentationKey(input: PresentationKeyInput, buffer?: PresentationKeyBuffer): PresentationKeyAction;
/**
 * True when the action changes which slide is shown, so callers can gate
 * side effects (rehearsal timing capture, audience sync) on real navigation.
 */
export declare function isNavigationAction(action: PresentationKeyAction): boolean;
//# sourceMappingURL=presentation-keymap.d.ts.map