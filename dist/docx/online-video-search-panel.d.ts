import { type OnlineVideoSearchProvider, type OnlineVideoSearchResult } from './online-video-search.js';
import { type EditorLocale } from './localization.js';
export interface VideoSearchPanel {
    element: HTMLElement;
    /** Shows the panel for `provider` (hidden without one) and clears earlier results. */
    reset(provider: OnlineVideoSearchProvider | undefined, locale: EditorLocale): void;
    /** Stops a search in flight (the dialog closed). */
    cancel(): void;
}
/**
 * Insert > Online Video's search box, shown only when the host gives a video search provider.
 * Results the allow-list does not accept are never listed; choosing one fills the address box.
 */
export declare function createVideoSearchPanel(hosts: () => readonly string[], choose: (result: OnlineVideoSearchResult) => void): VideoSearchPanel;
