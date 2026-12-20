export declare const SHAPE_THUMB_VIEW_BOX = "-1 -1 20 20";
/** The part of the preset geometry a thumbnail needs (`evaluatePresetShape`). */
export type PresetShapeOutline = (preset: string, width: number, height: number) => {
    svgPath: string;
} | undefined;
/** The outline of `preset` as SVG path data on the {@link SHAPE_THUMB_VIEW_BOX} grid. */
export declare function shapeThumbnailPathWith(evaluate: PresetShapeOutline, preset: string): string;
