/**
 * shape-preset-catalog.ts: the Insert > Shape picker catalogue shared by every
 * binding's toolbar/inspector.
 *
 * Pure data: each entry carries the preset geometry `type` (OOXML `a:prstGeom`
 * value the editor can insert), an English fallback `label`, the shared-i18n
 * `i18nKey`, and a framework-neutral icon descriptor ({@link ShapePresetGlyph}
 * name + optional utility-class modifier for rotation/skew). Each binding maps
 * the glyph name onto its own icon component/SVG.
 *
 * Order matters: bindings surface the first 12 entries as the quick "top
 * shapes" row, so new presets should be appended, not inserted.
 *
 * @module render/shape-preset-catalog
 */
/** Shape preset geometry types offered by the insert picker. */
export type ShapePresetType = 'rect' | 'roundRect' | 'ellipse' | 'cylinder' | 'rtArrow' | 'leftArrow' | 'upArrow' | 'downArrow' | 'triangle' | 'rtTriangle' | 'diamond' | 'parallelogram' | 'trapezoid' | 'pentagon' | 'hexagon' | 'octagon' | 'chevron' | 'star5' | 'star6' | 'star8' | 'plus' | 'heart' | 'cloud' | 'sun' | 'moon' | 'pie' | 'plaque' | 'teardrop' | 'line' | 'connector';
/** Framework-neutral glyph names each binding maps to its own icon set. */
export type ShapePresetGlyph = 'square' | 'circle' | 'database' | 'diamond' | 'minus' | 'moveRight' | 'plus' | 'triangle';
/** One entry of the Insert > Shape picker catalogue. */
export interface ShapePresetDef {
    /** Preset geometry inserted when picked (OOXML `a:prstGeom` value). */
    type: ShapePresetType;
    /** English fallback label (render sites may prefer `t(i18nKey)`). */
    label: string;
    /** Shared-i18n dictionary key for the label. */
    i18nKey: string;
    /** Neutral icon glyph name (see {@link ShapePresetGlyph}). */
    glyph: ShapePresetGlyph;
    /** Extra utility classes for the glyph (rotation/skew); `''` when none. */
    glyphClass: string;
}
/** The Insert > Shape picker catalogue (see module docs for ordering rules). */
export declare const SHAPE_PRESET_DEFS: readonly ShapePresetDef[];
//# sourceMappingURL=shape-preset-catalog.d.ts.map