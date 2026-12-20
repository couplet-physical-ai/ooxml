import type { OfficeUiColorCustom } from '../controls.js';
import { ViewerDialog } from './viewer-dialog.js';
/**
 * Office's More Colors dialog, Custom tab, on the shared `office-ui-color-custom`: the hue and
 * saturation square, the luminance slider, Hex, RGB and HSL fields and the New and Current
 * swatches. OK hands the colour (`#rrggbb`) to the caller.
 */
export declare class ViewerMoreColors {
    #private;
    readonly dialog: ViewerDialog;
    readonly picker: OfficeUiColorCustom;
    constructor(root: ShadowRoot);
    /** Opens on `current` (`#rrggbb`; black when it is not a colour) and reports the choice. */
    open(current: string | undefined, pick: (color: string) => void): void;
    close(): void;
}
