import type { RibbonControlId, RibbonGroupId } from './customization/index.js';
export declare const DESIGN_RIBBON_GROUPS: readonly {
    id: RibbonGroupId;
    labelKey: string;
}[];
export interface DesignRibbonState {
    editable: boolean;
    galleryOpen?: boolean;
    editorOpen?: boolean;
    backgroundOpen?: boolean;
    hasSlideSize?: boolean;
    hasBackground?: boolean;
}
export declare function designCommandState(id: RibbonControlId, state: DesignRibbonState): {
    disabled: boolean;
    active: boolean;
    expanded: boolean | undefined;
    hidden: boolean;
};
/** Presentation only: adapters retain their gallery, editor and inspector actions. */
export declare const DESIGN_RIBBON_COMMANDS: readonly {
    id: RibbonControlId;
    labelKey: string;
    titleKey: string;
    icon: string;
}[];
//# sourceMappingURL=ribbon-design-commands.d.ts.map