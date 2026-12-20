/**
 * Reset and clear actions of the properties inspector.
 *
 * Every binding shows the same five actions with the same gating, label key
 * and mutation, so the decisions live here and the views only paint them.
 * Each helper returns an {@link InspectorActionState} (is the control in the
 * DOM, is it enabled) and, where the action edits the document, the exact
 * patch to hand to the host's element, slide or chart update (one undo step).
 *
 * Canonical behaviour (PowerPoint's Reset Picture keeps the crop, which is
 * what Reset Crop is for):
 * - Reset Picture: visible on a picture; enabled when the host can edit and
 *   an effect or crop-to-shape override exists; clears `imageEffects` and
 *   `cropShape`, leaves crop insets alone.
 * - Reset Crop: visible on a picture; enabled when the host can edit and the
 *   picture is not `noCrop` locked; zeroes the four insets.
 * - Reset trim: visible only while editable media carries a trim; zeroes both.
 * - Clear series colour: visible per series only while editable and the series
 *   carries its own colour.
 * - Clear background: visible only while the slide has its own background;
 *   enabled when the host can edit; removes colour, picture, gradient, pattern.
 */
import type { PptxChartSeries, PptxElement, PptxSlide } from 'ooxml-core/pptx';
/** Translation keys of the five actions (identical in every binding). */
export declare const INSPECTOR_RESET_ACTION_KEYS: {
    readonly resetImage: 'pptx.image.resetImage';
    readonly resetCrop: 'pptx.image.resetCrop';
    readonly resetTrim: 'pptx.media.resetTrim';
    readonly clearSeriesColor: 'pptx.chart.clearSeriesColor';
    readonly clearBackground: 'pptx.slideBackground.clearBackground';
};
export interface InspectorActionState {
    /** The control is rendered at all. */
    visible: boolean;
    /** The control accepts activation. */
    enabled: boolean;
}
/** True when the picture carries an effect or crop-to-shape that Reset Picture would remove. */
export declare function hasImageOverrides(element: PptxElement): boolean;
export declare function imageResetState(element: PptxElement | undefined, canEdit: boolean, isPicture: boolean): InspectorActionState;
export declare function imageResetPatch(): Partial<PptxElement>;
export declare function cropResetState(element: PptxElement | undefined, canEdit: boolean, isPicture: boolean): InspectorActionState;
export declare function cropResetPatch(): Partial<PptxElement>;
export declare function mediaTrimResetState(media: {
    trimStartMs?: number;
    trimEndMs?: number;
} | undefined, canEdit: boolean): InspectorActionState;
export declare function mediaTrimResetPatch(): Partial<PptxElement>;
export declare function seriesColorClearState(series: Pick<PptxChartSeries, 'color'> | undefined, canEdit: boolean): InspectorActionState;
export declare function slideBackgroundClearState(slide: Pick<PptxSlide, 'backgroundColor' | 'backgroundImage' | 'backgroundGradient' | 'backgroundPattern'> | undefined, canEdit: boolean): InspectorActionState;
export declare function slideBackgroundClearPatch(): Partial<PptxSlide>;
//# sourceMappingURL=inspector-reset-actions.d.ts.map