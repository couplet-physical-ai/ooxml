import type { Color } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare const colorKey: (color: Color | undefined) => string;
export interface SwatchGrid {
    element: HTMLElement;
    value(): Color | undefined;
    set(color: Color | undefined): void;
    /** Focus the current choice. */
    focus(): void;
}
/** `noneLabel` names the "no colour" command (`Automatic` or `No Color`). */
export declare function swatchGrid(ctx: EditorContext, label: string, noneLabel: string, initial: Color | undefined, onChange?: (color: Color | undefined) => void): SwatchGrid;
