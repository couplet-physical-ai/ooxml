/**
 * slide-transition-label-keys.ts: i18n keys for every `PptxTransitionType`.
 *
 * WHY separate from `SLIDE_TRANSITION_OPTIONS`: that catalogue lists the 24
 * transitions React's Type select offers. Vue's transition panel offers 44 and
 * printed all of them as raw tokens (`wheelReverse`, `flythrough`,
 * `honeycomb`), and core parses 61. A lookup covering the whole union lets a
 * panel spell whatever it already offers without any binding gaining or losing
 * an entry from its select, which is what an option-list change would do.
 *
 * Wording follows PowerPoint's own Transitions gallery.
 *
 * @module render/slide-transition-label-keys
 */
import type { PptxTransitionType } from 'ooxml-core/pptx';
/** Wire token -> i18n key for every transition type core can parse. */
export declare const SLIDE_TRANSITION_LABEL_KEYS: Readonly<Record<PptxTransitionType, string>>;
//# sourceMappingURL=slide-transition-label-keys.d.ts.map