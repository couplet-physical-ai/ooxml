/**
 * `animation-media-commands` - pure helpers for OOXML `p:cmd` media playback
 * commands in the timing tree. A `p:cmd` node (parsed onto
 * {@link PptxNativeAnimation.commandString}) tells the player to drive a media
 * element (play / pause / seek) at a point in the slide timeline. These helpers
 * recognise the command, build the {@link TimelineStepCommand} carried on a
 * timeline step, and parse the command string into a browser-actionable verb.
 *
 * Framework-agnostic: the actual DOM `HTMLMediaElement` control lives in each
 * binding, which maps the parsed verb onto `play()` / `pause()` / `currentTime`.
 *
 * @module render/animation-media-commands
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { TimelineStepCommand } from './animation-timeline-types.js';
/**
 * Browser-actionable media command verbs we map from an OOXML `p:cmd` string.
 *
 * Deferred / unmapped forms (e.g. arbitrary `evt`/`verb` command strings with no
 * media meaning) resolve to `undefined` from {@link parseMediaCommand} and the
 * playback layer no-ops them.
 */
export type MediaCommandVerb = 'playFrom' | 'play' | 'pause' | 'stop' | 'togglePlay';
/** Result of parsing a `p:cmd` command string into a media verb. */
export interface ParsedMediaCommand {
    /** The recognised verb. */
    verb: MediaCommandVerb;
    /**
     * For `playFrom`, the seek target in seconds (OOXML encodes the argument in
     * seconds, e.g. `playFrom(2.5)`). Defaults to `0` when absent or unparseable.
     */
    seekSeconds?: number;
}
/**
 * True when a parsed native animation carries a non-empty `p:cmd` command
 * string. Such nodes have no preset effect and would otherwise be dropped by the
 * timeline builder; instead they become command steps.
 */
export declare function isMediaCommandAnimation(anim: PptxNativeAnimation): boolean;
/**
 * Build the {@link TimelineStepCommand} for a command animation, or `undefined`
 * when the animation carries no command string.
 */
export declare function buildStepCommand(anim: PptxNativeAnimation): TimelineStepCommand | undefined;
/**
 * Parse an OOXML `p:cmd/@cmd` string into a browser-actionable media verb.
 *
 * Recognised forms (case-insensitive):
 * - `playFrom(<seconds>)` -> seek to `<seconds>` then play.
 * - `play` / `resume` -> resume playback.
 * - `pause` -> pause playback.
 * - `stop` / `stopMedia` -> pause and rewind to the start.
 * - `togglePlay` / `togglePause` -> pause if playing, else play.
 *
 * `togglePause` is PowerPoint's own spelling: a video authored with "click to
 * pause" emits `<p:cmd type="call" cmd="togglePause"/>` in its interactiveSeq,
 * never `togglePlay`. Both name the same two-way toggle, so they map to one
 * verb; missing the alias made clicking such a video silently do nothing.
 *
 * Any other command string (including non-media `evt` / `verb` commands, or a
 * numeric verb code with no browser analogue) returns `undefined` so the caller
 * can no-op it.
 */
export declare function parseMediaCommand(commandString: string): ParsedMediaCommand | undefined;
//# sourceMappingURL=animation-media-commands.d.ts.map