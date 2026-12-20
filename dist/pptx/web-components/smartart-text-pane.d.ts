import type { PptxSmartArtData } from 'ooxml-core/pptx';
import type { OfficeSmartArtTextPaneLabels, OfficeUiSmartArtTextPane } from '../../smartart/smartart-text-pane.js';
type Translate = (key: string, params?: Record<string, string | number>) => string;
/** What a binding passes to `pptx-ui-smartart-text-pane` through `state`. */
export interface SmartArtTextPaneViewState {
    smartArtData: PptxSmartArtData | undefined;
    canEdit: boolean;
    translate?: Translate;
}
/**
 * Detail of `pptx-smartart-data-change`: the SmartArt data after the edit, ready to commit, and
 * the colour a style edit picked (for the recent colours list).
 */
export interface SmartArtTextPaneChange {
    smartArtData: PptxSmartArtData;
    recentColor?: string;
}
export type SmartArtTextPaneChangeEvent = CustomEvent<SmartArtTextPaneChange>;
export interface PptxUiSmartArtTextPaneElement extends OfficeUiSmartArtTextPane {
    state: SmartArtTextPaneViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-smartart-text-pane': PptxUiSmartArtTextPaneElement;
    }
}
/** The pane's text from the pptx dictionary (the keys every binding's text pane used). */
export declare function smartArtTextPaneLabels(t: Translate, count: number): OfficeSmartArtTextPaneLabels;
/**
 * `pptx-ui-smartart-text-pane`: the shared SmartArt text pane fed a pptx diagram, with
 * PowerPoint's inspector tools (append, move, sub-item, remove, per-node style). A binding sets
 * `state` and commits the `pptx-smartart-data-change` detail's `smartArtData` through its own
 * update path; the edits go through the pptx SmartArt facades (`smartart-text-pane-model`), so
 * every binding edits a diagram the same way.
 */
export declare function definePptxSmartArtTextPane(registry: CustomElementRegistry): void;
export {};
//# sourceMappingURL=smartart-text-pane.d.ts.map