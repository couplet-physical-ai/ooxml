import type { LocalizationKey } from './localization.js';
export declare const INSERT_LINK_BINDING = "Mod-k";
export declare const INSERT_COLUMN_BREAK_BINDING = "Mod-Shift-Enter";
export declare function insertLinkShortcutKeys(mac: boolean): string;
/**
 * Labels for the editor's ProseMirror key bindings. The help dialog lists exactly the bindings that
 * have a label here, and ribbon tooltips append the same keys ("Bold (Ctrl+B)"), so a shortcut is
 * documented in one place. A label that is also a ribbon control's English name links the two.
 */
/** The field keys (`field-commands.ts`), listed in the help dialog after the editor's bindings. */
export declare const FIELD_BINDING_LABELS: Record<string, LocalizationKey>;
export declare const EDITOR_BINDING_LABELS: Record<string, LocalizationKey>;
/** The shortcut for a ribbon control's English label, formatted for the platform, if it has one. */
export declare function shortcutHint(label: string, mac?: boolean): string | undefined;
