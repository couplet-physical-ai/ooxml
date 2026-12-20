import type { ResolvedCustomization } from './customization/customization-resolve.js';
import type { ToolbarActionId } from './toolbar-actions.js';
/** Every entry the overflow menu can offer. */
export type OverflowMenuEntryId = 'png' | 'pdf' | 'video' | 'gif' | 'saveAsPptx' | 'saveAsPpsx' | 'saveAsPptm' | 'saveAsPpt' | 'print' | 'copyImage' | 'accessibilityCheck' | 'keyboardShortcuts' | 'versionHistory' | 'documentProperties' | 'passwordProtection' | 'fontEmbedding' | 'digitalSignatures';
/** The canonical order of the entries (React's `OV` table). */
export declare const OVERFLOW_MENU_ENTRY_IDS: readonly OverflowMenuEntryId[];
/** What the binding knows that the customisation does not. */
export interface OverflowMenuGate {
    /**
     * The binding's own edit state (its read-only prop, Protected View, ...).
     * It is combined with the host's `capabilities.edit`.
     */
    canEdit: boolean;
    /** The legacy `hiddenActions` list; `export` there removes the export and Save As rows. */
    hiddenActions?: readonly ToolbarActionId[] | undefined;
    /** Whether the open deck has macros; `false` removes Save as .pptm, `undefined` keeps it. */
    hasMacros?: boolean | undefined;
}
/** True when the overflow menu offers `id` for this customisation and deck. */
export declare function isOverflowMenuEntryAvailable(resolved: ResolvedCustomization, id: OverflowMenuEntryId, gate: OverflowMenuGate): boolean;
/** The entries the overflow menu leaves out, for `filterMenuEntries`-style lists. */
export declare function hiddenOverflowMenuEntries(resolved: ResolvedCustomization, gate: OverflowMenuGate): ReadonlySet<OverflowMenuEntryId>;
/**
 * Drop the separator items a filtered menu no longer needs: leading, trailing
 * and doubled ones. For tables that keep separators as their own rows.
 */
export declare function compactMenuSeparators<T>(items: readonly T[], isSeparator: (item: T) => boolean): T[];
//# sourceMappingURL=overflow-menu.d.ts.map