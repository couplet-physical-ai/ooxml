/**
 * Ribbon KeyTips. The shared ribbon owns collapse and peek (`collapsible`); here, when the ribbon
 * is focused with Alt or F10 (the host fires `dve-keytips`), tab badges appear and the matching
 * letter opens that tab (`F` opens File); the tab's commands then show their own tips (see
 * ribbon-keytips.ts).
 */
export declare function attachRibbonBehavior(root: HTMLElement): void;
