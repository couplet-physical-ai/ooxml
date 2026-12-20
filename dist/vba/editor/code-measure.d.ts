/**
 * The code pane's column width, kept current. It is measured from a run of digits in the pane's
 * font; a pane created hidden measures 0, so it measures again at each update until it has a
 * width, whenever its size changes (it was shown, a splitter moved) and once the fonts have
 * loaded. A change redraws the pane, as does a resize (more or fewer lines fit).
 *
 * @module vba/editor/code-measure
 */
import type { ReactiveController, ReactiveControllerHost } from 'lit';
import { type ColumnWindow } from './code-lines.js';
export interface CodeMeasureHost extends ReactiveControllerHost {
    readonly renderRoot: HTMLElement | DocumentFragment;
    readonly ownerDocument: Document;
}
export declare class CodeMeasure implements ReactiveController {
    private readonly host;
    /** Pixel width of one column, or 0 before the pane has been laid out. */
    charWidth: number;
    private observer;
    private observed;
    private connected;
    constructor(host: CodeMeasureHost);
    /** The columns to draw of a long line for the textarea's scroll position and width. */
    columns(area: HTMLTextAreaElement | null): ColumnWindow;
    hostConnected(): void;
    hostDisconnected(): void;
    hostUpdated(): void;
    /** Measure again and redraw (a resize can change the lines that fit even at the same width). */
    private refresh;
    /** Measure the column width; true when it changed. */
    private measure;
    private observe;
    private makeObserver;
}
