import type { RibbonGroup, RibbonMenuItem } from 'ooxml-core/xlsx/ui';
export declare const sep: RibbonMenuItem;
export declare const items: (...ids: string[]) => RibbonMenuItem[];
export declare const SORT_FILTER_MENU: RibbonMenuItem[];
export declare const AUTOSUM_MENU: RibbonMenuItem[];
export declare function homeStyleGroups(): RibbonGroup[];
