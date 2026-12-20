import type { EditorCore } from './editor-core.js';
import { type WordProofingOptions } from './proofing-options.js';
import type { ReadAloudOptions } from './read-aloud-session.js';
import type { RibbonActionId } from 'ooxml-core/docx/ui';
import { type ResolvedWordCustomization, type WordCustomization } from './customization.js';
/** Host-controlled UI customisation; each value maps to one element property and attribute. */
export declare class ViewOptions {
    showThumbnails: boolean;
    showToolbar: boolean;
    readonly proofing: WordProofingOptions;
    /** File > Options > Display: Update fields before printing (Word's default is off). */
    updateFieldsBeforePrint: boolean;
    /** The host's Read Aloud options (`readAloud`); none keeps the defaults. */
    readAloud: ReadAloudOptions | null;
    hiddenActions: readonly RibbonActionId[];
    /** The host's `customization` object, as given. */
    customizationInput: WordCustomization | null;
    /** `customizationInput` resolved for the render sites. */
    customization: ResolvedWordCustomization;
}
/** Pushes the current options into the built shell; a no-op until the element connects. */
export declare function applyViewOptions(core: EditorCore): void;
