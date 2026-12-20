import type { EditorState } from 'prosemirror-state';
/** An empty SmartArt Styles or Change Colors gallery; the SmartArt UI fills it and applies picks. */
export declare function smartArtFormatGallery(kind: 'colors' | 'style'): HTMLElement;
export declare function buildSmartArtDesignPanel(panel: HTMLElement): void;
/**
 * Shows the tab while a SmartArt is selected (switching to it on entry), enables its commands when
 * the document can be edited and reflects the text pane's state on its toggle. Runs on every
 * editor refresh, so it returns at once when none of that changed (typing with no SmartArt
 * selected); the galleries are filled only when a SmartArt is selected, once the SmartArt UI has
 * loaded (it starts loading here if the diagram's own view has not started it).
 */
export declare function syncSmartArtDesign(toolbar: HTMLElement, state: EditorState, editable: boolean, textPaneOpen: boolean): void;
/** Translates the galleries' item names after a locale change, once the SmartArt UI has loaded. */
export declare function localizeSmartArtGalleries(root: HTMLElement): void;
