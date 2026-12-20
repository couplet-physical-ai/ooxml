import { type InkReplay } from '../ink/ink-replay.js';
import type { InkTarget } from './draw-targets.js';
/** Adds the Draw surface's styles to the shadow root (or document) of `node`, once. */
export declare function injectDrawStyles(node: Node): void;
export interface RunningReplay {
    replay: InkReplay;
    dispose(): void;
}
/** Starts Ink Replay of `targets` over `scroller`; `ended` runs when it has played through. */
export declare function startInkReplay(scroller: HTMLElement, targets: readonly InkTarget[], ended: () => void, canvasShown: () => boolean): RunningReplay | undefined;
