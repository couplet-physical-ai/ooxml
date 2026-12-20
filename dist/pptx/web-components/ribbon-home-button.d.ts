import type { RibbonHomeControlSpec, RibbonHomeControlState, RibbonHomeIntent, RibbonHomeViewState } from '../render/index.js';
/** One command button; `part` names which button of a shared id it is. */
export declare function makeHomeButton(doc: Document, control: RibbonHomeControlSpec, request: (intent: RibbonHomeIntent) => void, part?: string): HTMLButtonElement;
export declare function addButtonContent(doc: Document, button: HTMLButtonElement, control: RibbonHomeControlSpec): void;
/** Name, tooltip, visible caption and gating of one button. */
export declare function syncHomeButton(button: HTMLButtonElement, control: RibbonHomeControlSpec, state: RibbonHomeViewState, current: RibbonHomeControlState | undefined, options?: {
    caret?: boolean;
    hideSelf?: boolean;
}): void;
//# sourceMappingURL=ribbon-home-button.d.ts.map