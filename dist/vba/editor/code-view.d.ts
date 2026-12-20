/**
 * The code pane's view: the gutter of line numbers and the code area, a textarea over the drawn
 * lines (with a run of digits that measures the column width).
 *
 * @module vba/editor/code-view
 */
import { type TemplateResult } from 'lit';
export interface CodeViewInput {
    numbers: readonly TemplateResult[];
    lines: readonly TemplateResult[];
    scrollTop: number;
    scrollLeft: number;
    label: string;
    readOnly: boolean;
    on: {
        input(event: InputEvent): void;
        beforeInput(event: InputEvent): void;
        /** A composition (an input method) started or ended. */
        compose(event: CompositionEvent): void;
        keydown(event: KeyboardEvent): void;
        scroll(): void;
        /** The caret may have moved (a key released, a pointer released). */
        moved(): void;
        /** A pause in typing: the next typed text starts a new undo step. */
        seal(): void;
    };
}
export declare function renderCodeView(input: CodeViewInput): TemplateResult;
