/**
 * The inspector's picture colour effects (PowerPoint's Picture Color options):
 * colour wash, recolour (`a:clrChange`) and duotone, each a toggleable section
 * of field descriptors every binding draws with its one generic renderer, and
 * {@link pictureDuotonePresetPatch}, the typed action of the duotone preset
 * swatches a binding keeps as a native template.
 *
 * The descriptors read a `PptxElement` and write a `Partial<PptxElement>`: the
 * picture's `imageEffects` with one effect changed, the others kept. A
 * non-picture reads every effect as off and writes nothing. The artistic
 * effect gallery stays a native template: two bindings draw it with picture
 * thumbnails.
 *
 * @module render/inspector/picture-effect-fields
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { DuotonePreset } from '../image-duotone-canvas.js';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
export type PictureEffectSection = InspectorSectionDescriptor<PptxElement, Partial<PptxElement>>;
/** The colour wash a picture starts with when it is switched on. */
export declare const PICTURE_DEFAULT_COLOR_WASH: {
    readonly color: '#0066cc';
    readonly opacity: 40;
};
/** The recolour a picture starts with: white to black. */
export declare const PICTURE_DEFAULT_COLOR_CHANGE: {
    readonly clrFrom: '#ffffff';
    readonly clrTo: '#000000';
};
/** The duotone a picture starts with: black shadows, white highlights. */
export declare const PICTURE_DEFAULT_DUOTONE: {
    readonly color1: '#000000';
    readonly color2: '#ffffff';
};
/** Colour wash (a tint laid over the picture): colour and strength. */
export declare const PICTURE_COLOR_WASH_SECTION: PictureEffectSection;
/** Recolour (`a:clrChange`): one colour of the picture replaced by another, or made transparent. */
export declare const PICTURE_RECOLOR_SECTION: PictureEffectSection;
/** Duotone: the picture mapped between a shadow and a highlight colour. */
export declare const PICTURE_DUOTONE_SECTION: PictureEffectSection;
/** The duotone preset swatches' action: apply `preset`'s two colours. */
export declare function pictureDuotonePresetPatch(element: PptxElement, preset: Pick<DuotonePreset, 'shadow' | 'highlight'>): Partial<PptxElement>;
/** The three colour effects as a section list, what a generic renderer takes. */
export declare const PICTURE_EFFECT_SECTIONS: readonly PictureEffectSection[];
//# sourceMappingURL=picture-effect-fields.d.ts.map