import type { ParagraphFormat } from './paragraph-format.js';
/** Everything the ruler draws, in CSS pixels at 100% zoom (96 per inch). */
export interface RulerGeometry {
    pageWidth: number;
    marginLeft: number;
    marginRight: number;
    /** Current paragraph's indents, measured from the margins. */
    indentLeft: number;
    indentRight: number;
    /** Extra first-line offset from the left indent: positive first line, negative hanging. */
    firstLine: number;
}
export declare const PX_PER_INCH = 96;
/** Marker positions from the page's left edge: first-line, left indent, right indent. */
export declare function markerPositions(geometry: RulerGeometry): {
    firstLine: number;
    left: number;
    right: number;
};
export type RulerMarker = 'first-line' | 'left' | 'right';
/** The paragraph fields a marker dragged to `x` (px from the page's left edge) changes. */
export declare function markerChange(marker: RulerMarker, x: number, geometry: RulerGeometry): Partial<Pick<ParagraphFormat, 'leftInches' | 'rightInches' | 'special' | 'specialInches'>>;
type RulerChange = ReturnType<typeof markerChange>;
/**
 * Word's horizontal ruler above the page, on the shared `office-ui-ruler`: inch ticks counted
 * from the left margin, the margins shaded, and draggable markers for the current paragraph's
 * first-line, left and right indents. Dragging snaps to sixteenths of an inch and applies as one
 * undoable step on release (`onChange`). Margin edges and tab stops are not draggable.
 */
export declare function createRuler(onChange?: (change: RulerChange) => void): HTMLElement;
/** Positions the ruler's parts for `geometry`; `zoom` matches the page's CSS zoom. */
export declare function updateRuler(ruler: HTMLElement, geometry: RulerGeometry, zoom: number): void;
export {};
