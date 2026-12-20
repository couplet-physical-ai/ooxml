import type { VbaTranslate } from './strings/index.js';
import type { VbaMacroEntry } from './types.js';
export interface MacroOptionsDraft {
    macro: VbaMacroEntry;
    shortcut: string;
    description: string;
    /** The validation message shown under the shortcut field. */
    error: string;
}
export interface MacroOptionsActions {
    hasShortcuts?: boolean;
    change(draft: MacroOptionsDraft): void;
    save(draft: MacroOptionsDraft): void;
    cancel(): void;
}
/** "Ctrl+" or "Ctrl+Shift+" for the letter typed. */
export declare function shortcutPrefix(key: string, t: VbaTranslate): string;
/**
 * The dialog stays in the tree while closed (`draft` null), so closing it returns focus to the
 * Options button the way every `<office-ui-dialog>` does.
 */
export declare function renderMacroOptions(draft: MacroOptionsDraft | null, t: VbaTranslate, actions: MacroOptionsActions): import("lit").TemplateResult<1>;
