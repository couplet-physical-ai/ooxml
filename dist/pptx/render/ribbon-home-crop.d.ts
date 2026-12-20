import type { RibbonHomeControlSpec, RibbonHomeViewState } from './ribbon-home-spec.js';
/** The control ids that are the picture Crop split button. */
export type RibbonCropControlId = 'home.arrange.crop' | 'pictureFormat.size.crop';
/**
 * The Crop split button: the main half toggles crop mode, the caret opens the
 * Crop to Aspect Ratio menu. `large` draws Office's tall Size-group button
 * (glyph over the caption); the Home strip keeps its compact one.
 */
export declare function cropControlSpec(id: RibbonCropControlId, large?: boolean): RibbonHomeControlSpec;
export interface CropHomeInput {
    editable: boolean;
    /** A single croppable picture is selected; an open crop session also enables the button. */
    canCrop: boolean;
    /** On-canvas crop mode is active (the Crop button is pressed). */
    cropActive: boolean;
    /** The host hid the crop entry points (the `crop` toolbar action). */
    hideCrop?: boolean;
}
/** The state of one Crop split button: its main half and its caret. */
export declare function cropHomeControls(id: RibbonCropControlId, input: CropHomeInput): RibbonHomeViewState['controls'];
/** Picture Format > Size: the Crop split button. */
export declare function pictureSizeHomeControls(input: CropHomeInput): RibbonHomeViewState['controls'];
/** What a binding does for each Crop split button request. */
export interface CropRequestHandlers {
    /** The main half: enter crop mode, or commit it when already open. */
    toggle(): void;
    aspect(ratioWidth: number, ratioHeight: number): void;
    fill(): void;
    fit(): void;
}
/**
 * Route a Crop split button request (`value` is the picked menu row, or none
 * for the main half) to the binding's crop commands. Every binding and both
 * crop entry points dispatch through this one decision.
 */
export declare function dispatchCropRequest(value: string | number | undefined, handlers: CropRequestHandlers): void;
//# sourceMappingURL=ribbon-home-crop.d.ts.map