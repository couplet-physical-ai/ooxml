import type { Command } from 'ooxml-core/xlsx/ui';
import { type RenderScope } from './controls.js';
import type { RibbonControl } from 'ooxml-core/xlsx/ui';
type SelectControl = Extract<RibbonControl, {
    kind: 'select';
}>;
type GalleryControl = Extract<RibbonControl, {
    kind: 'gallery';
}>;
/** A native `<select>` (number format, ...) or, with `editable`, a combo box (font, size). */
export declare function renderSelect(scope: RenderScope, control: SelectControl, command: Command): HTMLElement;
/**
 * The combo's list with its current value in it (a workbook font that is not installed, a size
 * typed by hand), in sorted place, so the open list marks and scrolls to it as Excel's does.
 */
export declare function withCurrent<T extends {
    value: string;
    label: string;
}>(items: readonly T[], current: string): readonly (T | {
    value: string;
    label: string;
})[];
/**
 * Parses preview SVG markup into a node without scripts, foreign content, event handlers or
 * script URLs (style names in a preview can come from the workbook).
 */
export declare function safeSvg(doc: Document, markup: string): Element | null;
/**
 * A gallery command (Format as Table, Cell Styles): a large button with a caret, as Excel shows it
 * on a ribbon of ordinary width, opening every item as preview tiles in a grid.
 */
export declare function renderGallery(scope: RenderScope, control: GalleryControl, command: Command): HTMLElement;
export {};
