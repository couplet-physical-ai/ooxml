/**
 * Where each gallery sits and which contextual tabs a selection shows; bindings only render it.
 *
 * @module render/ribbon-galleries/gallery-placements
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { ResolvedCustomization } from '../customization/customization-resolve.js';
import type { RibbonControlId, RibbonGroupId } from '../customization/ribbon-control-ids.js';
import type { RibbonContextualTabId } from '../toolbar-actions.js';
import type { RibbonGalleryId } from './gallery-types.js';
import type { PictureStripGroup } from '../../web-components/picture-ribbon-state.js';
/** One gallery inside a group: the gallery and the control id it is tagged with. */
export interface RibbonGalleryPlacement {
    gallery: RibbonGalleryId;
    control: RibbonControlId;
    /**
     * `inline`: a strip of the first tiles in the ribbon plus a "more" button
     * (PowerPoint's in-ribbon galleries). `dropdown`: a single trigger button.
     */
    mode: 'inline' | 'dropdown';
}
export interface RibbonGalleryGroupPlacement {
    group: RibbonGroupId;
    /** i18n key of the group caption. */
    labelKey: string;
    label: string;
    galleries: readonly RibbonGalleryPlacement[];
    /** The `pptx-ui-ribbon-home-<strip>` drawn after the galleries (Picture Format > Size). */
    strip?: 'picture-size' | 'chart-selection';
    pictureStrip?: PictureStripGroup;
    contextualStrip?: boolean;
    arrange?: boolean;
}
/** Galleries the format inspector shows as panels (`mode="panel"`) instead of the ribbon. */
export declare const INSPECTOR_GALLERIES: readonly RibbonGalleryId[];
/** The groups each contextual tab renders, in order. */
export declare const CONTEXTUAL_TAB_GROUPS: Record<RibbonContextualTabId, readonly RibbonGalleryGroupPlacement[]>;
/**
 * Galleries that live on the fixed tabs, as dropdown triggers inside groups
 * those tabs already render: Home > Drawing (Quick Styles, Shape Effects,
 * replacing the old disabled Shape Effects placeholder), Home > Paragraph
 * (the Bullets / Numbering libraries, next to their toggles) and Design >
 * Variants (a new group after Themes).
 */
export declare const FIXED_TAB_GALLERIES: readonly RibbonGalleryPlacement[];
/** The contextual tabs a selection of `element` brings up, in PowerPoint's order. */
export declare function contextualTabsForElement(element: PptxElement | null): RibbonContextualTabId[];
/** {@link contextualTabsForElement} minus the tabs the host hid. */
export declare function visibleContextualTabs(element: PptxElement | null, resolved?: ResolvedCustomization): RibbonContextualTabId[];
/** i18n key of a contextual tab's caption. */
export declare function contextualTabLabelKey(tab: RibbonContextualTabId): string;
/**
 * The tab to show: `active` unless it is a contextual tab the selection no
 * longer brings up, in which case the ribbon falls back to Home (as
 * PowerPoint does when you deselect a picture while on Picture Format).
 */
export declare function resolveActiveRibbonTab<T extends string>(active: T | RibbonContextualTabId, visibleContextual: readonly RibbonContextualTabId[], fallback: T): T | RibbonContextualTabId;
//# sourceMappingURL=gallery-placements.d.ts.map