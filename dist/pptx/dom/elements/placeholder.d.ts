import type { ElementRenderer } from '../types.js';
/**
 * Fallback renderer for element types without a dedicated renderer yet
 * (`table`, `chart`, `smartArt`, `media`, `ink`, `ole`, ...): a typed,
 * visually distinct placeholder box positioned exactly where the element
 * belongs, labelled with the element type.
 *
 * The box carries `data-element-id` and `data-element-type` so tests (and
 * follow-up renderer work) can find and replace it precisely.
 */
export declare const renderPlaceholderElement: ElementRenderer;
//# sourceMappingURL=placeholder.d.ts.map