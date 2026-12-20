/**
 * Framework-neutral state and intents for the shared Transitions ribbon view
 * (`pptx-ui-ribbon-transitions`). Hosts own the slide, history and persistence;
 * this module only describes what the controls show and what they may request.
 *
 * @module render/ribbon-transitions-state
 */
import type { PptxSlideTransition, PptxTransitionType } from 'ooxml-core/pptx';
import type { RibbonTransitionDraft } from './ribbon-transitions.js';
export type RibbonTransitionsTranslate = (key: string, params?: Record<string, string>) => string;
/** Controlled Transitions tab state. The host derives it from the ACTIVE slide. */
export interface RibbonTransitionsViewState {
    draft: RibbonTransitionDraft;
    /** The slide's transition, used only to list and select the Sound entries. */
    transition?: PptxSlideTransition;
    editable: boolean;
    inspectorOpen?: boolean;
    translate?: RibbonTransitionsTranslate;
}
export type RibbonTransitionsIntent = {
    kind: 'preview';
} | {
    kind: 'preset';
    value: PptxTransitionType;
} | {
    kind: 'duration';
    value: number;
} | {
    kind: 'advanceOnClick';
    value: boolean;
} | {
    kind: 'advanceAfter';
    value: boolean;
} | {
    kind: 'advanceAfterText';
    value: string;
} | {
    kind: 'applyToAll';
} | {
    kind: 'sound';
    value: string;
} | {
    kind: 'soundFile';
    file: File;
} | {
    kind: 'soundPreview';
} | {
    kind: 'inspector';
};
export declare const TRANSITION_DURATION_MAX_SEC = 20;
export declare function transitionsLabel(state: RibbonTransitionsViewState, key: string, fallback: string, params?: Record<string, string>): string;
/** Reject malformed programmatic intents as well as disabled pointer/keyboard picks. */
export declare function canRequestTransitions(state: RibbonTransitionsViewState, intent: RibbonTransitionsIntent): boolean;
/** The draft fields a control intent changes; `undefined` for non-draft intents. */
export declare function ribbonTransitionsDraftPatch(intent: RibbonTransitionsIntent): Partial<RibbonTransitionDraft> | undefined;
/** Commit only the edited fields, so an intervening edit can survive a stale ribbon draft. */
export declare function ribbonTransitionsIntentUpdates(intent: RibbonTransitionsIntent, draft: RibbonTransitionDraft): Partial<PptxSlideTransition> | undefined;
/**
 * The transition fields a Sound pick writes (None, a stock sound, or a picked
 * file). Resolves `undefined` when there is nothing to commit, e.g. a failed
 * file read. Reading the bytes is the only async step; committing stays native.
 */
export declare function ribbonTransitionsSoundChange(intent: RibbonTransitionsIntent): Promise<Partial<PptxSlideTransition> | undefined>;
/** The `data:` URL of the slide's stock sound, for the host's own audio playback. */
export declare function ribbonTransitionStockSoundUrl(transition: PptxSlideTransition | undefined): string | undefined;
//# sourceMappingURL=ribbon-transitions-state.d.ts.map