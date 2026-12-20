import type { RibbonHomeControlSpec, RibbonHomeControlState, RibbonHomeViewState } from '../render/index.js';
/**
 * What a popup currently shows, as one string. A host re-assigns `state` after
 * every render; repainting an open popup each time would replace the node under
 * the pointer and swallow the click, so the popup repaints only when this changes.
 */
export declare function popupSignature(control: RibbonHomeControlSpec, current: RibbonHomeControlState | undefined, state: RibbonHomeViewState): string;
//# sourceMappingURL=ribbon-home-signature.d.ts.map