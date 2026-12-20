/**
 * Accessibility utilities for the PowerPoint viewer.
 *
 * Provides functions for computing reading order, generating ARIA labels,
 * determining ARIA roles, and detecting reduced-motion preferences.
 *
 * Pure (framework-agnostic): consumed by every binding's element renderer.
 *
 * @module render/accessibility
 */
import type { PptxElement } from 'ooxml-core/pptx';
export { isElementMarkedDecorative } from './element-decorative.js';
/**
 * Computes a reading-order index for each element on a slide.
 *
 * Elements are sorted top-to-bottom first, then left-to-right for elements
 * at roughly the same vertical position (within a tolerance band).
 * Returns a `Map<elementId, tabIndex>` with 1-based indices.
 *
 * @param elements - The flat list of elements on the current slide.
 * @param tolerancePx - Vertical tolerance for grouping elements into the
 *   same "row" (default 20px).
 * @returns Map from element ID to 1-based reading order index.
 */
export declare function computeReadingOrder(elements: readonly PptxElement[], tolerancePx?: number): Map<string, number>;
/** Facts about an element that outrank its type when choosing an ARIA role. */
export interface AriaRoleOptions {
    /**
     * The element carries a click / hover action, a text hyperlink, or is a zoom
     * tile. Derive it with `isElementActionable` rather than by hand, so every
     * binding classifies the same deck the same way.
     */
    actionable?: boolean;
}
/**
 * Maps a PptxElement to its appropriate ARIA role.
 *
 * - image / picture => "img"
 * - table => "table"
 * - group => "group"
 * - chart => "img" (complex visualisation treated as image)
 * - text / shape with text => "text" is not valid; use undefined and rely on
 *   aria-label alone. However, shapes without text act as decorative images.
 * - connector => "img"
 * - media => "application"
 *
 * @param element - The element to determine a role for.
 * @param options - Overrides that outrank the element's type.
 * @returns The ARIA role string, or undefined when none is needed.
 */
export declare function getAriaRole(element: PptxElement, options?: AriaRoleOptions): string | undefined;
/**
 * What a reader is told about the element beyond its name, for an element whose content a name
 * cannot hold: a chart's data, read out series by series (`chartDataDescription` in core, which
 * every product's chart host uses). Undefined when there is nothing to add.
 *
 * A chart is announced as an image, so without this the numbers it plots reach nobody: its name is
 * the alt text or the title, and the SVG's own `<desc>` is pruned with the rest of the subtree.
 */
export declare function getAriaDescription(element: PptxElement): string | undefined;
/**
 * Generates a human-readable ARIA label for an element.
 *
 * Priority:
 * 0. Decorative (issue G16): empty label, unless the element is actionable
 *    (PowerPoint disables "Mark as decorative" once an action is attached).
 * 1. Image altText (for image/picture elements)
 * 2. Text content (for text-bearing elements)
 * 3. Chart title (from chartData)
 * 4. Element type fallback label
 *
 * @param element - The element to generate a label for.
 * @param options - `actionable` outranks the decorative flag, mirroring
 *   {@link getAriaRole}.
 * @returns A descriptive string for the `aria-label` attribute.
 */
export declare function getAriaLabel(element: PptxElement, options?: AriaRoleOptions): string;
/**
 * Returns an `aria-roledescription` string for an element, providing
 * assistive-technology users with a more specific description of the
 * element's purpose than the generic ARIA role alone.
 *
 * @param element - The element to describe.
 * @returns A human-readable role description, or undefined when none is needed.
 */
export declare function getAriaRoleDescription(element: PptxElement): string | undefined;
/**
 * Queries the `prefers-reduced-motion: reduce` media query.
 *
 * @returns `true` if the user prefers reduced motion, `false` otherwise.
 */
export declare function prefersReducedMotion(): boolean;
/**
 * Returns a CSS-property object (framework-agnostic; spreadable into any
 * binding's style prop) that disables or tones
 * down animations and transitions when the user's OS-level
 * `prefers-reduced-motion: reduce` setting is active.
 *
 * When reduced motion is **not** preferred the function returns an empty
 * object so it can always be spread into a style prop safely.
 *
 * @returns CSS properties that suppress animations when appropriate.
 */
export declare function getReducedMotionStyles(): Record<string, string | number>;
//# sourceMappingURL=accessibility.d.ts.map