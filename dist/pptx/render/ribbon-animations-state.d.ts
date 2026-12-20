import type { PptxAnimationPreset } from 'ooxml-core/pptx';
import type { AnimationGroup } from './animation-authoring.js';
import type { AnimationApplyGroup } from './motion-path-authoring.js';
import type { RibbonAnimationEditing } from './ribbon-animation-editing.js';
/** Commands that carry no payload; the host decides what each one does natively. */
export type RibbonAnimationsCommand = 'preview' | 'effectOptions' | 'animationPane' | 'trigger' | 'remove';
/**
 * Controlled Animations tab state. Hosts own the slide model, selection,
 * history and the inspector; the view only reflects these values.
 */
export interface RibbonAnimationsViewState {
    /** False in read-only hosts: every authoring intent is rejected. */
    editable: boolean;
    /** Whether an element is selected; effects always target one element. */
    hasSelection: boolean;
    /** Whether the Animation Pane (inspector) is open; reflected as pressed. */
    paneOpen?: boolean;
    /** Transient highlight while a host's Preview is playing, where it tracks one. */
    previewActive?: boolean;
    /** Live slide, selection and history commit for the editor's timing tools. */
    editing?: RibbonAnimationEditing | undefined;
    translate?: (key: string) => string;
}
export type RibbonAnimationsIntent = {
    kind: 'command';
    value: RibbonAnimationsCommand;
}
/** `preset` is a preset name, or a motion-path catalogue id for `motionPath`. */
 | {
    kind: 'add';
    group: AnimationApplyGroup;
    preset: string;
};
/** One gallery column: a bucket's caption key and the presets filed under it. */
export interface RibbonAnimationsCategory {
    group: AnimationGroup;
    labelKey: string;
    fallback: string;
    presets: readonly PptxAnimationPreset[];
}
export declare const ANIMATION_RIBBON_CATEGORIES: readonly RibbonAnimationsCategory[];
export declare function animationsLabel(state: RibbonAnimationsViewState, key: string, fallback: string): string;
/** Everything except opening the pane needs an editable host and a selected element. */
export declare function animationsGated(state: RibbonAnimationsViewState): boolean;
/** Reject malformed programmatic intents as well as disabled pointer/keyboard picks. */
export declare function canRequestAnimations(state: RibbonAnimationsViewState, intent: RibbonAnimationsIntent): boolean;
//# sourceMappingURL=ribbon-animations-state.d.ts.map