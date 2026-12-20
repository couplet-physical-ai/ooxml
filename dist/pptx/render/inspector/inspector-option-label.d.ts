/**
 * The caption of a select field's choice, the one rule every binding's generic
 * renderer applies: a choice from the document (a slide title, a custom show
 * name) shows its own label, any other its translated key.
 *
 * @module render/inspector/inspector-option-label
 */
import type { InspectorFieldOption } from './inspector-field-model.js';
/** A binding's translator; `params` fill the `{{name}}` slots of the text. */
export type InspectorOptionTranslate = (key: string, params?: Record<string, string>) => string;
/**
 * The caption a binding shows for `option`: its own label, else the translated
 * key with its `labelArgs` (themselves translation keys) translated into it.
 */
export declare function inspectorOptionLabel(option: InspectorFieldOption, t: InspectorOptionTranslate): string;
//# sourceMappingURL=inspector-option-label.d.ts.map