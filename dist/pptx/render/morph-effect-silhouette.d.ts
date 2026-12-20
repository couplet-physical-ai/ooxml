/**
 * A morphing shape's silhouette shadow, glow and inner shadow, dissolved the way
 * PowerPoint dissolves them (see `morph-effect-carry`): the outgoing end's
 * effects, riding the box at `1 - p`, and the incoming end's at `p`.
 *
 * Both ends are layers of ONE filter on the arriving shape (`silhouette-morph-
 * registry` hands it the outgoing end, scaled into the arriving frame). Each
 * layer reads the morph's eased progress from the `--pptx-morph-p` custom
 * property, which this module animates on the same container as the other
 * effect keyframes (an `@property` registration makes it interpolate).
 *
 * @module render/morph-effect-silhouette
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** Registers the property so the keyframes interpolate it instead of flipping it. */
export declare const MORPH_PROGRESS_PROPERTY = "@property --pptx-morph-p {\n\tsyntax: '<number>';\n\tinherits: true;\n\tinitial-value: 1;\n}";
/**
 * Registers the dissolve of an arriving silhouette shape and returns whether it
 * applies (`underGhost`: the outgoing end's effects stay with the ghost) (the arriving end paints a silhouette and the outgoing one has effects
 * that differ from it once scaled into the arriving frame).
 */
export declare function registerSilhouetteDissolve(from: PptxElement, to: PptxElement, painter?: 'alone' | 'underGhost'): boolean;
//# sourceMappingURL=morph-effect-silhouette.d.ts.map