import type { BackstageHandlers } from './backstage-pages.js';
type T = (text: string) => string;
/**
 * Word's Customize Ribbon: every tab, group and command with a checkbox, and Move up and Move
 * down buttons that reorder the groups of a tab and the commands of a group. Unchecked commands go
 * into `hiddenActions`; groups and tabs left empty disappear. The choices are kept on this device
 * (`ooxml.docx.ribbonLayout`) and Reset puts Word's layout back. Drawn into `host`, the pane the
 * File > Options dialog shows for the Customize Ribbon category.
 */
export declare function renderCustomizeRibbon(host: HTMLElement, handlers: BackstageHandlers, t: T): void;
export {};
