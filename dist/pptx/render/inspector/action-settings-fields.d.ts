/**
 * The inspector's Action Settings (PowerPoint's Action Settings dialog: what a
 * click on, or a pointer over, an element does), as field descriptors every
 * binding draws with its one generic renderer, once per trigger.
 *
 * The target is the trigger's context: the action the element carries, the
 * type the user has picked but not finished (`pendingType`), and the deck's
 * slides and custom shows, which the slide and show choices are resolved from
 * at render time (`optionsOf`). A change is an {@link ActionSettingsChange}:
 * the type to hold as pending, and the action to commit once it can carry its
 * target (`canCommitActionType`): "Go to URL", "Go to Slide" and "Custom Show"
 * are held until their target is filled in, so an unfinished pick never stamps
 * an empty action onto the element.
 *
 * @module render/inspector/action-settings-fields
 */
import type { ElementAction, ElementActionType, PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
/** One trigger's Action Settings context. */
export interface ActionSettingsTarget {
    trigger: 'click' | 'hover';
    /** The action the element carries for this trigger, if any. */
    action: ElementAction | undefined;
    /** The type picked but not yet committed (it still needs its target). */
    pendingType?: ElementActionType;
    /** The deck's slides in order, by title (`undefined` for an untitled slide). */
    slideTitles: readonly (string | undefined)[];
    customShows: readonly {
        id: string;
        name: string;
    }[];
}
/** What an Action Settings control did. */
export interface ActionSettingsChange {
    /** The type to hold as picked. */
    pendingType: ElementActionType;
    /** The action to write to the element, once it can carry its target. */
    commit?: ElementAction;
}
export type ActionSettingsSection = InspectorSectionDescriptor<ActionSettingsTarget, ActionSettingsChange>;
/** The type the trigger shows: the pending pick, else the committed one. */
export declare function actionSettingsType(target: ActionSettingsTarget): ElementActionType;
/** One trigger's fields (untitled: each binding heads it On Click or On Hover). */
export declare const ACTION_SETTINGS_SECTION: ActionSettingsSection;
/** One trigger's fields as a section list, what a generic renderer takes. */
export declare const ACTION_SETTINGS_SECTIONS: readonly ActionSettingsSection[];
/**
 * The Action Settings context of `element`'s `trigger`: its action (an action
 * that parses back as `none` still lends its URL or slide, so a half-made
 * action keeps its target), the pending pick and the deck's choices.
 */
export declare function actionSettingsTargetOf(element: PptxElement, trigger: 'click' | 'hover', pendingType: ElementActionType | undefined, 
/** The deck's slides, or only their count when a binding has no more. */
slides: readonly PptxSlide[] | number, customShows: readonly {
    id: string;
    name: string;
}[]): ActionSettingsTarget;
//# sourceMappingURL=action-settings-fields.d.ts.map