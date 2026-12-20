import { type ImageObject } from 'ooxml-core/xlsx';
import type { GridView } from './grid-view.js';
/** Whether a picture carries Picture Style 3-D (a camera or a bevel) the grid draws. */
export declare const pictureHas3d: (picture: ImageObject) => boolean;
export declare class DrawingLayer {
    #private;
    constructor(view: GridView);
    /** Charts depend on cell values: bump after model changes so they redraw. */
    invalidate(): void;
    /** Redraws every drawing on the next paint (text measured again) without ending a drag. */
    redraw(): void;
    render(): void;
    deselect(): void;
    /** Closes an open form control drop-down list. */
    closeDropDown(): void;
    /** Moves the selected drawing by a few pixels (arrow keys); false when nothing is selected. */
    nudge(dx: number, dy: number): boolean;
    destroy(): void;
}
