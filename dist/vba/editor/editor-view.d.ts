/**
 * The VBA editor window's layout: the title bar, the toolbar, the side panel and the code panes
 * with a splitter between them, then a splitter and the bottom panel. The editor builds the parts;
 * this places them and sizes the side and the bottom from the splitters.
 *
 * @module vba/editor/editor-view
 */
import { type TemplateResult } from 'lit';
import type { VbaTranslate, VbaUiStrings } from '../strings/index.js';
import type { VbaEditorModule, VbaHighlighter } from '../types.js';
export declare const SIDE_SIZE: {
    min: number;
    max: number;
    initial: number;
};
export declare const BOTTOM_SIZE: {
    min: number;
    max: number;
    initial: number;
};
export interface EditorViewInput {
    t: VbaTranslate;
    modal: boolean;
    title: string;
    toolbar: TemplateResult;
    banner: string;
    side: TemplateResult;
    explorerOpen: boolean;
    sideWidth: number;
    bottomHeight: number;
    bottomOpen: boolean;
    panes: TemplateResult;
    bottom: TemplateResult;
    close(): void;
    resizeSide(value: number): void;
    resizeBottom(value: number): void;
    codeChange(event: Event): void;
}
export interface CodePanesInput {
    debug: import('./debugger.js').EditorDebugger | null;
    running: boolean;
    t: VbaTranslate;
    locked: boolean;
    active: string;
    modules: readonly VbaEditorModule[];
    editable: boolean;
    locale: string;
    strings: Partial<VbaUiStrings> | null;
    highlighter: VbaHighlighter | null;
}
/** A code pane per opened module (only the active one shows), or the notice when none does. */
export declare function renderPanes(input: CodePanesInput): TemplateResult;
export declare function renderEditorView(input: EditorViewInput): TemplateResult;
