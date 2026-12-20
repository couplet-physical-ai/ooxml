import type { VisioShape } from 'ooxml-core/visio';
import type { RibbonCommand } from './ribbon-parts.js';
/** Paint menu checks use source property state; mixed selections have no checked choice. */
export declare function renderPaintMenus(root: ShadowRoot, shapes: readonly VisioShape[], reason: string, set: (element: RibbonCommand | null, reason: string) => void): void;
