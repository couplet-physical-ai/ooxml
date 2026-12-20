import type { EditorState } from 'prosemirror-state';
import type { DocumentModel } from 'ooxml-core/docx';
import type { ChartDesignGalleryKind } from './chart-design-galleries.js';
/** An empty gallery of the tab; `chart-design-galleries.ts` fills it, a pick is a ribbon action. */
export declare function chartDesignGallery(kind: ChartDesignGalleryKind): HTMLElement;
export declare function buildChartDesignPanel(panel: HTMLElement): void;
/** Shows the tab while a chart is selected (switching to it on entry) and fills its controls. */
export declare function syncChartDesign(toolbar: HTMLElement, state: EditorState, editable: boolean, theme?: DocumentModel['theme']): void;
