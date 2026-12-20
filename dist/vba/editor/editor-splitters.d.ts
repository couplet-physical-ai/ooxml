/**
 * The editor's splitters: between the side panel and the code, and between the code and the bottom
 * panel. Each is a focusable WAI-ARIA window splitter (`role="separator"` with its value in
 * pixels): drag it, or use the arrow keys (Shift for bigger steps), Home and End.
 *
 * @module vba/editor/editor-splitters
 */
import { type TemplateResult } from 'lit';
export interface SplitterInput {
    /** `vertical` sits between side-by-side panels and moves left and right. */
    orientation: 'vertical' | 'horizontal';
    value: number;
    min: number;
    max: number;
    label: string;
    /** The id of the panel it sizes. */
    controls: string;
    /** True when dragging right (vertical) or down (horizontal) makes the panel smaller. */
    inverted?: boolean;
    change(value: number): void;
}
export declare const clampSize: (value: number, min: number, max: number) => number;
/** The new size for a key, or null when the key does not move the splitter. */
export declare function splitterKey(input: SplitterInput, event: KeyboardEvent): number | null;
export declare function renderSplitter(input: SplitterInput): TemplateResult;
