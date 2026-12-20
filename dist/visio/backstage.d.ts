import type { OfficeBackstageItem } from '../controls.js';
/** Visio's File (backstage) pages, in Visio's order. Save and Close act without a page. */
export declare const BACKSTAGE_ITEMS: readonly [readonly ['info', 'Info'], readonly ['new', 'New'], readonly ['open', 'Open'], readonly ['save', 'Save'], readonly ['save-as', 'Save As'], readonly ['print', 'Print'], readonly ['share', 'Share'], readonly ['export', 'Export'], readonly ['close', 'Close']];
export declare const BACKSTAGE_FOOTER: readonly [readonly ['account', 'Account'], readonly ['feedback', 'Feedback'], readonly ['options', 'Options']];
export type BackstagePage = Exclude<(typeof BACKSTAGE_ITEMS)[number][0] | (typeof BACKSTAGE_FOOTER)[number][0], 'save' | 'close' | 'options'>;
/** The navigation items, with optional disabled states (Save and Close follow the drawing). */
export declare function backstageItems(state?: Partial<Record<string, {
    disabled: boolean;
    title?: string;
}>>): OfficeBackstageItem[];
/**
 * Visio's backstage: a full-window File view with a navigation column and one page per item.
 * Static application structure only; document values are filled in later as text.
 */
export declare function createBackstage(doc: Document): HTMLElement;
