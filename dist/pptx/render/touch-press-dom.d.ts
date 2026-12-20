/**
 * DOM wiring of the touch long-press and double-tap recogniser (issue #290).
 *
 * `installTouchPress(root)` listens to pointer events on a viewer's root and,
 * for touch and pen, turns a long-press into a synthetic `contextmenu` and a
 * double-tap into a synthetic `dblclick` on the element the finger pressed.
 * Every binding's existing `contextmenu` / `dblclick` handler therefore gets the
 * touch path for free, with the touch coordinates, and nothing is duplicated.
 *
 * Only elements that opt in react: an ancestor carrying
 * `data-pptx-touch-press` with the space-separated actions `menu` (long-press)
 * and/or `dblclick` (double-tap). Editable text keeps the browser's own touch
 * behaviour (selection, the editing callout). After a long-press the click the
 * release produces is swallowed, and a native `contextmenu` or `dblclick` that
 * follows a synthetic one (Android fires both) is dropped so nothing opens twice.
 *
 * @module touch-press-dom
 */
/** The opt-in attribute; its value lists the actions (`menu`, `dblclick`). */
export declare const TOUCH_PRESS_ATTRIBUTE = "data-pptx-touch-press";
/** A touch action a control opts into. */
export type TouchPressAction = 'menu' | 'dblclick';
/** How long (ms) after a synthetic gesture its native twin is ignored. */
export declare const TOUCH_PRESS_SUPPRESS_MS = 800;
/** Reads the actions an opt-in host declares. */
export declare function touchPressActions(host: Element): ReadonlySet<TouchPressAction>;
/**
 * Starts the touch long-press / double-tap wiring on `root` and returns the
 * teardown. `root` is the binding's viewer root (or any ancestor of the opt-in
 * controls); listeners run in the capture phase so a control that stops
 * propagation of `pointerdown` still gets its gesture.
 */
export declare function installTouchPress(root: HTMLElement): () => void;
//# sourceMappingURL=touch-press-dom.d.ts.map