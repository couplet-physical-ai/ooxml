import type { BuildingBlockActionState, BuildingBlockAvailabilityInput } from './building-block-actions.js';
import type { ShortcutReferenceGroup } from './viewer-preferences.js';
/**
 * Framework-free parts of the slide show dialogs a host renders itself: Set Up Slide Show, Custom
 * Shows, the Broadcast dialog and the keyboard shortcut help. The settings and show edits are in
 * `building-block-show-settings` and `building-block-custom-shows`; this file holds the request
 * kinds, which of the four can run now, the shortcut catalogue as data, and the honest answer for
 * Broadcast.
 */
/** What a toolbar control or shortcut asked the host to show. */
export type ShowDialogRequest = {
    kind: 'setUpSlideShow';
} | {
    kind: 'customShows';
}
/** The shortcut help was opened (`open`) or closed; the host shows or hides its own. */
 | {
    kind: 'shortcuts';
    open: boolean;
};
export type ShowDialogActionId = 'setUpSlideShow' | 'customShows' | 'broadcast' | 'shortcuts';
/**
 * Which of the four can run now. Set Up and Custom Shows write the deck, so they follow the
 * same edit gate as the other workflows. The shortcut help is read-only data and always
 * available. Broadcast needs a collaboration service the building blocks do not run, so it is
 * never available here (see {@link describeBroadcastSupport}).
 */
export declare function describeShowDialogActions(input: BuildingBlockAvailabilityInput): Record<ShowDialogActionId, BuildingBlockActionState>;
/**
 * Broadcast streams the presenter's slide to viewers through a collaboration service (a Yjs
 * WebSocket server or peer-to-peer signaling) and enters a presenter session. The building
 * blocks neither run nor own one, so they cannot start or stop a broadcast. A host that has its
 * own service passes `collaboration` (role `owner`) to the hook and presents with its own
 * controls.
 */
export interface BroadcastSupport {
    supported: false;
    reason: 'unsupported';
    /** Why: no service is run by the building blocks. */
    requires: 'collaboration-service';
}
export declare function describeBroadcastSupport(): BroadcastSupport;
/** One entry of the keyboard shortcut help, translated. */
export interface ShortcutCatalogueEntry {
    /** Stable id, from the translation key (for example `toolbar.undo`). */
    id: string;
    /** The translation key of the description, for a host with its own dictionary. */
    descriptionKey: string;
    /** The description in the viewer's current language. */
    description: string;
    /** The keys as the viewer's help shows them (`Ctrl/Cmd` stands for either). */
    keys: string;
    /** `keys` split into its alternatives (`Ctrl/Cmd+Y`, ...). */
    alternatives: string[];
    group: ShortcutReferenceGroup;
    /** The group heading in the viewer's current language. */
    groupLabel: string;
}
/** The shortcut help as data, in help order, descriptions and headings through `translate`. */
export declare function describeShortcutCatalogue(translate: (key: string) => string): ShortcutCatalogueEntry[];
//# sourceMappingURL=building-block-show-dialogs.d.ts.map