import type { PresentationContextMenuSection } from '../render/presentation-context-menu.js';
import type { SlidePaneContextMenuEntry } from '../render/slide-pane-context-menu.js';
import type { ContextMenuViewItem } from './context-menu-model.js';
type Translate = (key: string, params?: Record<string, string | number>) => string;
/** What the element, canvas and host-extension entry lists share. */
interface MenuEntryLike {
    id: string;
    labelKey: string;
    /** Present on host entries, whose label is already translated. */
    label?: string;
    separatorBefore?: boolean;
    danger?: boolean;
    disabled?: boolean;
    checked?: boolean;
}
/**
 * View rows for an element or canvas entry list (built-in and host entries).
 * `isAvailable` greys out an offered command the host wired no handler for:
 * a menu that changes shape per host is the drift the shared lists prevent.
 */
export declare function contextMenuViewItems(entries: readonly MenuEntryLike[], t: Translate, isAvailable?: (id: string) => boolean): ContextMenuViewItem[];
/** View rows for the slide-thumbnail menu; Delete is tinted and counted labels interpolate. */
export declare function slidePaneViewItems(entries: readonly SlidePaneContextMenuEntry[], t: Translate, selectedCount: number): ContextMenuViewItem[];
/** View rows for the slide-show menu: section rules, with a heading where the section has one. */
export declare function presentationViewItems(sections: readonly PresentationContextMenuSection[], t: Translate): ContextMenuViewItem[];
export {};
//# sourceMappingURL=context-menu-items.d.ts.map