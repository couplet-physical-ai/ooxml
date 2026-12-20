import type { LocalTextReplacement } from './collaboration-text-session-delta.js';
import type { InlineListSeed } from './inline-list-types.js';
export interface CollaborationNativeInput extends LocalTextReplacement {
    /** Direction is authoritative even where beforeinput omits target ranges. */
    deleteDirection?: 'backward' | 'forward';
}
/** Native DOM length, not text matching, determines a collapsed deletion span. */
export declare function resolveCollaborationNativeRange(range: CollaborationNativeInput | undefined, previous: string, current: string): LocalTextReplacement | undefined;
/** Capture native intent before another input listener mutates the DOM. */
export declare function observeCollaborationInlineInput(root: HTMLElement, getSeed: () => InlineListSeed, apply: (range: CollaborationNativeInput | undefined) => void, settled: () => void): {
    blocked: () => boolean;
    reason: () => "composition-active" | "input-active" | undefined;
    dispose(): void;
};
//# sourceMappingURL=collaboration-inline-input.d.ts.map