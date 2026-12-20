import { type VisioPage, type VisioShape } from 'ooxml-core/visio';
import type { RibbonCommand } from './ribbon-parts.js';
/** Accent 1-6 of the page theme, or the Office colours a theme-less drawing uses. */
export declare function pageAccentColor(page: VisioPage | undefined, accent: number): string;
/**
 * Selection state for Home > Shape Styles: the Quick Styles gallery and the Effects presets follow
 * the same admission as Fill and Line, as do Bevel and 3-D Rotation.
 */
export declare function renderShapeStyleControls(root: ShadowRoot, shapes: readonly VisioShape[], reason: string, set: (element: RibbonCommand | null, reason: string) => void, page?: VisioPage): void;
