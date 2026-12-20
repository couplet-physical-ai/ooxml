/**
 * `element-action-options` - the option catalogue for an element's "Action
 * Settings" inspector panel (PowerPoint's Insert > Action dialog).
 *
 * WHY shared: the mapping from `ElementActionType` to a translation key is
 * plain data that every binding's action panel needs verbatim, and the three
 * types that take an extra input before they can commit (`url`, `slide`,
 * `customShow`) are a rule, not a rendering decision. Keeping the list here
 * means adding a new action kind updates all five bindings at once instead of
 * five hand-typed copies drifting apart.
 *
 * @module render/element-action-options
 */
import type { ElementActionType } from 'ooxml-core/pptx';
/** One entry of the action-type select, with its dictionary key. */
export interface ElementActionOption {
    value: ElementActionType;
    labelKey: string;
}
/** Action kinds selectable for an element's click / hover trigger. */
export declare const ELEMENT_ACTION_TYPE_OPTIONS: readonly ElementActionOption[];
/**
 * Action kinds that stay unusable until the user supplies a target.
 *
 * WHY this is a shared rule rather than a per-binding `if`: `url` and `slide`
 * serialise to an OOXML action that parses straight back as `none` while their
 * target is missing, so the panel that just wrote one would immediately read it
 * back as "no action". `customShow` does not have that particular failure mode
 * (`ppaction://customshow?id=` with an empty id still parses back as
 * `customShow`, just target-less), but committing it with no id would still
 * write a custom-show action that names no show, so it is held back the same
 * way. Every binding needs the same test to know when a picked type may be
 * committed and when it must only be held in the panel.
 */
export declare function actionTypeNeedsTarget(type: ElementActionType): boolean;
/**
 * The action type an Action Settings trigger should show right now.
 *
 * WHY: a panel that derives its select purely from the committed element
 * round-trips a freshly picked "Go to URL" back to "None" (see
 * {@link actionTypeNeedsTarget}), so the input the user still has to fill in
 * never appears and those two action kinds are unreachable. The locally picked
 * ("pending") type therefore wins until the element really carries an action.
 *
 * @param pendingType - The type the user just picked, if any.
 * @param committedType - The type read back off the element.
 */
export declare function resolveActionType(pendingType: ElementActionType | undefined, committedType: ElementActionType | undefined): ElementActionType;
/**
 * Whether a picked action type can be written to the element yet.
 *
 * Target-free kinds (navigation verbs, `none`) commit on the spot; `url`,
 * `slide` and `customShow` wait for their target (see
 * {@link actionTypeNeedsTarget}).
 *
 * @param target - The target values the panel currently holds.
 */
export declare function canCommitActionType(type: ElementActionType, target: {
    url?: string;
    slideIndex?: number;
    customShowId?: string;
}): boolean;
/**
 * Clamp a user-entered, 1-based slide number to a valid 0-based slide index.
 *
 * The inspector shows slide numbers the way the audience sees them (1-based),
 * while `ElementAction.slideIndex` is 0-based; doing the conversion here keeps
 * the off-by-one out of every binding's template.
 *
 * @returns The 0-based index, or `undefined` when the input is not a number.
 */
export declare function toSlideIndex(oneBased: number, slideCount: number): number | undefined;
//# sourceMappingURL=element-action-options.d.ts.map