/**
 * Which Format pane section holds each existing inspector panel, so the five
 * bindings place their panels the same way.
 *
 * @module render/inspector/format-panel-sections
 */
import type { FormatSectionId } from './format-sections.js';
/**
 * Where each binding's existing panels go. A binding whose panel combines two
 * concerns splits it along these lines (React's fill-and-stroke card renders
 * its fill part under `fill` and its line part under `outline`).
 */
export declare const FORMAT_PANEL_SECTIONS: {
    readonly slideProperties: 'slide';
    readonly slideBackground: 'slide';
    readonly text: 'font';
    readonly textEffects: 'font';
    readonly textBox: 'paragraph';
    readonly image: 'picture';
    readonly table: 'table';
    readonly chart: 'chart';
    readonly smartArt: 'smartArt';
    readonly media: 'media';
    readonly ole: 'object';
    readonly quickStyles: 'fill';
    readonly fill: 'fill';
    readonly stroke: 'outline';
    readonly connectorArrows: 'outline';
    readonly effects: 'effects';
    readonly shapeType: 'arrange';
    readonly groupInfo: 'arrange';
    readonly layerOrder: 'arrange';
    readonly lock: 'arrange';
    readonly geometry: 'sizePosition';
    readonly transform: 'sizePosition';
    readonly accessibility: 'altText';
    readonly actionSettings: 'action';
};
export type FormatPanelId = keyof typeof FORMAT_PANEL_SECTIONS;
/** Whether the binding's `panel` belongs in `section`. */
export declare function formatPanelIn(panel: FormatPanelId, section: FormatSectionId): boolean;
//# sourceMappingURL=format-panel-sections.d.ts.map