/**
 * What every {@link PptxAiBridge} must guarantee to the proposal store and the
 * write tools: a read made right after a write returns that write, with no
 * render, tick or await in between. "Apply all" replays several proposals in one
 * tick, each on the deck the previous one left, so a bridge that serves the last
 * rendered state silently drops all but the final write to each field. Writes
 * also keep the deck load, or every staged proposal would be dropped.
 *
 * @module ai/bridge-contract
 */
import type { PptxAiBridge } from './bridge.js';
/**
 * Drive `bridge` through consecutive slide, theme and deck writes in a single
 * tick and report every read that did not see the write before it. Returns an
 * empty list for a conforming bridge. The deck needs at least one element on
 * its first slide, and is left edited: run this on a throwaway deck.
 */
export declare function checkPptxAiBridgeReadsItsWrites(bridge: PptxAiBridge): string[];
//# sourceMappingURL=bridge-contract.d.ts.map