import { type Command, type EditorContext } from 'ooxml-core/xlsx/ui';
import { DrawState } from '../../ink/draw-state.js';
/** The Draw tab's state of an editor, which drives its grid's ink layer. */
export declare function drawState(ctx: EditorContext): DrawState;
/** Every Draw tab command. */
export declare function drawCommands(): Command[];
/** The Draw tab's pen strip: the shared `office-ui-ink-pens`, run through the Draw commands. */
export declare function renderPenStrip(ctx: EditorContext, update: (refresh: () => void) => void): HTMLElement;
