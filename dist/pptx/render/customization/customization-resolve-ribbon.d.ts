import type { RibbonContextualTabId, ToolbarActionId } from '../toolbar-actions.js';
import type { RibbonCustomization } from './customization-types.js';
import type { RibbonControlId, RibbonGroupId } from './ribbon-control-ids.js';
export interface ResolvedRibbonCustomization {
    actions: Set<ToolbarActionId>;
    contextualTabs: Set<RibbonContextualTabId>;
    groups: Set<RibbonGroupId>;
    controls: Set<RibbonControlId>;
}
/** Split a host's ribbon customisation into the sets the render sites read. */
export declare function resolveRibbonCustomization(ribbon: RibbonCustomization | undefined): ResolvedRibbonCustomization;
//# sourceMappingURL=customization-resolve-ribbon.d.ts.map