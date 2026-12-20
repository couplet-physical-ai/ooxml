import type { RibbonControlId, RibbonGroupId } from './customization/index.js';
import type { RibbonGroupView } from './ribbon-command-view.js';
/** View-only command metadata; hosts retain all document and dialog operations. */
export interface SlideShowRibbonCommand {
    id: RibbonControlId;
    labelKey: string;
    icon: string;
    tooltipKey?: string;
    unsupported?: boolean;
}
export interface SlideShowRibbonGroup {
    id: RibbonGroupId;
    labelKey: string;
    commands: readonly SlideShowRibbonCommand[];
}
export declare const SLIDE_SHOW_COMMAND_GROUPS: readonly SlideShowRibbonGroup[];
/**
 * Translated `pptx-ui-ribbon-section` groups for a command catalogue: labels and ScreenTips
 * through `t`, unsupported commands disabled.
 */
export declare function ribbonGroupViews(t: (key: string) => string, groups: readonly SlideShowRibbonGroup[]): RibbonGroupView[];
//# sourceMappingURL=ribbon-slide-show-commands.d.ts.map