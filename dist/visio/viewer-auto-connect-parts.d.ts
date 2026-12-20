import type { VisioAutoConnectDirection } from 'ooxml-core/visio/ui';
import type { Master } from './stencil-catalog.js';
/** An arrow or bar position in viewport pixels. */
export interface AutoConnectArrow {
    direction: VisioAutoConnectDirection;
    x: number;
    y: number;
}
/** One AutoConnect arrow. Out of the tab order: the arrows are a pointer aid. */
export declare function autoConnectArrow(doc: Document, arrow: AutoConnectArrow, hasNeighbour: boolean): HTMLButtonElement;
/** The mini toolbar of Quick Shapes beside an arrow. */
export declare function autoConnectBar(doc: Document, arrow: AutoConnectArrow, masters: readonly Master[]): HTMLElement;
