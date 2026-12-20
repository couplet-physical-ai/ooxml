import { type RibbonIcon } from './ribbon-icons.js';
/** The icon shown on a collapsed group's button, by the group's English name. */
export declare const GROUP_ICONS: Readonly<Record<string, RibbonIcon>>;
export declare const fitPanel: (panel: HTMLElement) => void;
export declare const attachRibbonOverflow: (root: HTMLElement) => () => void;
export declare const closeRibbonOverflow: (scope?: Node) => void;
export declare const refitRibbon: (root: HTMLElement) => void;
