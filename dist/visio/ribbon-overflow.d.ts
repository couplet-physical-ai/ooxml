import { type RibbonGroupOverflow } from '../ribbon/group-overflow.js';
/** The icon on a collapsed group's button, by the group's name. */
export declare const GROUP_ICONS: Readonly<Record<string, string>>;
/**
 * Visio collapses ribbon groups into buttons, from the right, when the window is too narrow for
 * them (on Home: Editing first, Clipboard last). The folding is ooxml-ui's shared
 * `attachRibbonGroupOverflow`; this supplies Visio's group icons.
 */
export declare function wireRibbonOverflow(ribbon: HTMLElement): RibbonGroupOverflow;
