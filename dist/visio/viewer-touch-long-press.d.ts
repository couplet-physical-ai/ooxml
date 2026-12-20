import type { ViewerController } from './controller.js';
import type { Gesture } from './viewer-gesture-state.js';
/**
 * Holding a finger still on a shape, then lifting it, opens its context menu like a right-click.
 * The menu opens on release, as Windows does: a popover opened under a finger that is still down
 * is light-dismissed by that finger's own pointerup.
 */
export declare function armLongPress(view: (Window & typeof globalThis) | null, drag: Gesture, shape: Element, event: PointerEvent, live: () => boolean): void;
/**
 * What lifting a finger that never dragged does, if anything: open the context menu after a long
 * press, or select the thin shape the tap landed beside (the browser click hit empty paper).
 */
export declare function touchRelease(drag: Gesture, controller: ViewerController): ((view: (Window & typeof globalThis) | null) => void) | undefined;
