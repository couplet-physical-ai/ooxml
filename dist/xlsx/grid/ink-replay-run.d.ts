import { type InkReplay } from '../../ink/ink-replay.js';
import type { GridView } from './grid-view.js';
/** Starts Ink Replay of the shown sheet's ink; `ended` runs when it has played through. */
export declare function startInkReplay(view: GridView, ended: () => void): InkReplay | undefined;
