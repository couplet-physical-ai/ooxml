import type { ViewerController } from './controller.js';
/** Visio's shape and page context menus; commands the core lacks are shown disabled. */
export declare function createContextMenus(doc: Document): HTMLElement[];
/**
 * Right-click, Shift+F10 or the Menu key on the canvas: a shape menu for the shape under the
 * pointer (selecting it first, as Visio does) or a page menu on empty paper.
 */
export declare function wireContextMenus(root: ShadowRoot, viewport: HTMLElement, controller: ViewerController, 
/** Told where a shape's menu opened (and the menu's box), so a Mini Toolbar can sit above it. */
onShapeMenu?: (x: number, y: number, menu?: DOMRect) => void, 
/** Runs just before a menu opens (the host commands are added here). */
beforeOpen?: (menu: HTMLElement, target: 'shape' | 'page') => void): () => void;
