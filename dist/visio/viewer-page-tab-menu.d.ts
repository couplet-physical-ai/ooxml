import { type ViewerController } from './controller.js';
/**
 * Visio's page tab menu: Insert, Delete, Rename, Duplicate, the moves, Reorder Pages and Page
 * Setup, for the page whose tab was right-clicked (it becomes the current page first).
 */
export declare function createPageTabMenu(doc: Document): HTMLElement;
/** Enable the commands for the current page and edit state, as the All pages list does. */
export declare function syncPageTabMenu(menu: HTMLElement, controller: Pick<ViewerController, 'state'>): void;
/**
 * Right-click, Shift+F10 or the Menu key on a page tab: select that page, then open the page tab
 * menu at the pointer (or under the tab from the keyboard).
 */
export declare function wirePageTabMenu(root: ShadowRoot, controller: ViewerController): () => void;
