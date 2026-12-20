/**
 * The Text Effects sections of the inspector (Format Text Effects: text shadow,
 * glow and reflection) as field descriptors every binding draws with its one
 * generic renderer. Each is a toggleable section: switching it on writes the
 * defaults below, switching it off clears every field of that effect.
 *
 * The descriptors read the element's `TextStyle` and produce a
 * `Partial<TextStyle>`. These are RUN properties (`a:rPr/a:effectLst`) and a
 * run is painted from its own style, so apply the patch to the body and every
 * run: `applyTextStyleUpdate(element, patch, null)`, the whole-text update the
 * ribbon uses. `textStylePatch` alone changes only the body, which the slide
 * does not show for text whose runs carry their own formatting.
 *
 * The defaults and bounds are the ones React's and Svelte's hand-built panels
 * use (the labels React's), so the same gesture writes the same `a:effectLst`
 * in every binding. The run CSS these fields drive is `text-effects.ts`
 * (`buildTextShadowCss`, `buildTextGlowFilter`); reflection renders through
 * `reflection.ts`.
 *
 * @module render/inspector/text-effect-fields
 */
import type { TextStyle } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
/** What the Text Effects descriptors edit: the element's text style (absent for none). */
export type TextEffectTarget = TextStyle | undefined;
export type TextEffectSection = InspectorSectionDescriptor<TextEffectTarget, Partial<TextStyle>>;
/** Text shadow, glow and reflection, in the order every pane lists them. */
export declare const TEXT_EFFECT_SECTIONS: readonly TextEffectSection[];
//# sourceMappingURL=text-effect-fields.d.ts.map