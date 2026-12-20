/**
 * Which replaced regions survive resolution: a region the host also hid
 * (as a panel, a dialog or a File page) is dropped, so hiding always wins.
 *
 * @module render/customization/customization-resolve-regions
 */
import type { BackstagePage } from '../backstage.js';
import type { ViewerRegionId, ViewerRegionRenderer } from './customization-regions.js';
import type { ViewerCustomization, ViewerDialogId, ViewerPanelId } from './customization-types.js';
export declare function resolveRegions(c: ViewerCustomization, hiddenPanels: ReadonlySet<ViewerPanelId>, hiddenDialogs: ReadonlySet<ViewerDialogId>, hiddenPages: ReadonlySet<BackstagePage>): Map<ViewerRegionId, ViewerRegionRenderer>;
//# sourceMappingURL=customization-resolve-regions.d.ts.map