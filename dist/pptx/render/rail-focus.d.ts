/**
 * Keyboard focus in a slide rail. PowerPoint keeps focus on the selected
 * thumbnail as the user pages through slides; a virtual window removes the
 * row that held focus once it scrolls out, which dropped focus to the page
 * and stopped keyboard paging in the rail.
 */
/**
 * Only a bare Enter inserts a new slide after the focused thumbnail. Chords
 * such as Command+Return must bubble to the presentation shortcuts unchanged.
 */
export declare function isSlideRailInsertKey(event: Pick<KeyboardEvent, 'key' | 'ctrlKey' | 'altKey' | 'metaKey' | 'shiftKey' | 'defaultPrevented'>): boolean;
/**
 * True when keyboard focus is inside the rail list, or was until a render
 * removed the row that held it.
 */
export declare function railHasFocus(list: Element | null | undefined): boolean;
/** Move focus to the current slide's row, without scrolling the rail. */
export declare function focusCurrentRow(list: Element | null | undefined): void;
//# sourceMappingURL=rail-focus.d.ts.map