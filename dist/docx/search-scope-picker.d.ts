import type { SearchController } from './search-controller.js';
import type { EditorLocale } from './localization.js';
export interface ScopePicker {
    /** The labelled list, hidden when Find searches the body only. */
    readonly element: HTMLLabelElement;
    readonly select: HTMLSelectElement;
    /** Lists the document's stories again (in the locale) and shows the controller's choice. */
    sync(): void;
}
export declare function createScopePicker(controller: SearchController, locale: () => EditorLocale, enabled: boolean): ScopePicker;
