/**
 * `motion-path-presets`: the authoring catalogue of PowerPoint motion-path
 * effects (Lines, Arcs, Turns, Shapes, Loops).
 *
 * WHY a path string and not a preset id: OOXML carries a motion path as free
 * form geometry in `p:animMotion/@path`; the integer `presetID` on a `path`
 * class node is informational and is NOT how PowerPoint reconstructs the
 * curve. So a preset here is a *named path string*, and applying one simply
 * writes that string onto the element's animation. Anything the user then
 * drags stays representable, and a deck authored elsewhere round-trips through
 * the same field.
 *
 * Coordinate space: the numbers are fractions of the SLIDE box, measured from
 * the animated element's own centre (`pathEditMode="relative"`), which is what
 * PowerPoint emits. `0.25 0` means "a quarter of the slide width to the right
 * of where the shape sits". Keeping the catalogue in the wire units means no
 * conversion happens on apply or save, only on render.
 *
 * The shapes/loops use x fractions of 0.125 against y fractions of 0.2222 so
 * they read as visually round on the 16:9 canvas the viewer renders at
 * (0.125 * 1280 === 0.2222 * 720 === 160 px).
 *
 * @module render/motion-path-presets
 */
/** PowerPoint's five motion-path families, in ribbon order. */
export type MotionPathFamily = 'lines' | 'arcs' | 'turns' | 'shapes' | 'loops';
/** One named motion path offered by the authoring UI. */
export interface MotionPathPreset {
    /** Stable id, also the i18n label suffix (`pptx.animation.motionPath.preset.<id>`). */
    id: string;
    /** Which PowerPoint gallery family the preset belongs to. */
    family: MotionPathFamily;
    /** OOXML path data in slide fractions, relative to the element centre. */
    path: string;
}
/**
 * Every motion-path preset, grouped by family in gallery order. Lines travel a
 * quarter of the slide, matching the distance PowerPoint's own line presets use
 * for a shape dropped near the middle of a slide.
 */
export declare const MOTION_PATH_PRESETS: readonly MotionPathPreset[];
/** The five families in gallery order, for building grouped UI. */
export declare const MOTION_PATH_FAMILIES: readonly MotionPathFamily[];
/** i18n key for a family heading (`Lines`, `Arcs`, ...). */
export declare function motionPathFamilyLabelKey(family: MotionPathFamily): string;
/** i18n key for a preset's label (`Right`, `Arc Up`, ...). */
export declare function motionPathPresetLabelKey(presetId: string): string;
/** Look a preset up by id. */
export declare function motionPathPresetById(presetId: string): MotionPathPreset | undefined;
/** Every preset in one family, in catalogue order. */
export declare function motionPathPresetsByFamily(family: MotionPathFamily): MotionPathPreset[];
/**
 * Reverse lookup: the preset id whose path string matches `path`, or
 * `undefined` for a hand-dragged (custom) path. Lets the panel name the applied
 * effect instead of showing raw path data.
 */
export declare function motionPathPresetIdForPath(path: string | undefined): string | undefined;
/** The path applied by the ribbon's one-click "Path Animation" command. */
export declare const DEFAULT_MOTION_PATH_PRESET_ID = "lineRight";
//# sourceMappingURL=motion-path-presets.d.ts.map