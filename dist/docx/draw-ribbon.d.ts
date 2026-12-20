import { type DrawState } from '../ink/draw-state.js';
import { type EditorLocale, type LocalizationKey } from './localization.js';
import type { DrawKey } from './locales/draw.js';
/** A Draw tab string: the editor's own or one of the tab's (merged when the tab loads). */
export type DrawText = LocalizationKey | DrawKey;
/** Why a Draw command cannot run now, or undefined when it can. */
export interface DrawAvailability {
    /** Drawing on the pages (tools, pens, Draw with Touch). */
    draw?: DrawText | undefined;
    inkToShape?: DrawText | undefined;
    inkToMath?: DrawText | undefined;
    replay?: DrawText | undefined;
    /** Ink Replay is running (its button shows pressed). */
    replaying?: boolean;
}
/** The pen strip's element loads with the Draw tab: an editor that never draws never downloads it. */
export declare function defineDrawElements(): Promise<void>;
export declare function buildDrawPanel(panel: HTMLElement): void;
/** Pressed tools, the pen gallery, the pen's thickness and each command's availability. */
export declare function syncDrawRibbon(toolbar: HTMLElement, state: DrawState, availability: DrawAvailability, locale: EditorLocale): void;
