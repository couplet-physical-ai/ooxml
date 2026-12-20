/**
 * The Shape Effects gallery's tiles: one entry per menu item, each knowing
 * how to edit a `ShapeStyle`, whether a style already carries it, and how
 * its preview looks.
 *
 * @module render/ribbon-galleries/shape-effects-entries
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
import type { TileEffects } from './gallery-preview-svg.js';
import type { RibbonGalleryContext } from './gallery-types.js';
import type { ReflectionPresetSpec, ShadowPresetSpec } from 'ooxml-core/drawingml';
export declare const EFFECT_TILE: {
    width: number;
    height: number;
};
export interface ShapeEffectEntry {
    id: string;
    labelKey: string;
    label: string;
    labelParams?: Readonly<Record<string, string | number>>;
    edit: (style: ShapeStyle) => ShapeStyle;
    matches: (style: ShapeStyle) => boolean;
    preview: () => string;
}
export interface ShapeEffectSectionSpec {
    id: string;
    title: string;
    columns: number;
    entries: ShapeEffectEntry[];
}
export declare const KEY = "pptx.gallery.shapeEffects";
export declare function near(a: number | undefined, b: number, tolerance?: number): boolean;
export declare function hasColor(value: string | undefined): boolean;
export declare function accentHex(scheme: string, ctx: RibbonGalleryContext): string;
export declare function tile(id: string, color: string, effects?: TileEffects, fill?: boolean): string;
export declare function noneEntry(id: string, key: string, label: string, color: string, edit: ShapeEffectEntry['edit'], matches: ShapeEffectEntry['matches']): ShapeEffectEntry;
export declare function shadowEntries(group: string, specs: readonly ShadowPresetSpec[], color: string): ShapeEffectEntry[];
export declare function reflectionEntry(spec: ReflectionPresetSpec, color: string): ShapeEffectEntry;
export declare function hasReflection(style: ShapeStyle): boolean;
//# sourceMappingURL=shape-effects-entries.d.ts.map