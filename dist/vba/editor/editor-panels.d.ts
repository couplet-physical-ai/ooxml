/**
 * The VBA editor's panels as templates over the editor's state: the toolbar, the side (Project
 * Explorer and Properties window) and the error list.
 *
 * @module vba/editor/editor-panels
 */
import { type TemplateResult } from 'lit';
import type { DebugAction, EditorDebugger } from './debugger.js';
import type { VbaTranslate, VbaUiStrings } from '../strings/index.js';
import type { VbaDiagnosticEntry, VbaEditorModule, VbaEditorProject } from '../types.js';
export interface ToolbarState {
    debug: EditorDebugger | null;
    editable: boolean;
    running: boolean;
    canUndo: boolean;
    canRedo: boolean;
    hasCode: boolean;
    module: VbaEditorModule | null;
    explorerOpen: boolean;
}
export interface ToolbarActions {
    debugAction(action: DebugAction): void;
    insert(kind: 'standard' | 'class'): void;
    remove(): void;
    undo(): void;
    redo(): void;
    find(replace: boolean): void;
    run(): void;
    reset(): void;
    toggleExplorer(): void;
}
export declare function renderToolbar(state: ToolbarState, t: VbaTranslate, actions: ToolbarActions): TemplateResult<1>;
export interface PropertiesState {
    module: VbaEditorModule;
    draft: string;
    error: string;
    editable: boolean;
}
export declare function renderProperties(state: PropertiesState, t: VbaTranslate, actions: {
    input(name: string): void;
    commit(): void;
    revert(): void;
}): TemplateResult<1>;
export interface SideState {
    project: VbaEditorProject | null;
    /** The selected module's id, and the module itself (null when none). */
    selected: string;
    module: VbaEditorModule | null;
    open: boolean;
    locale: string;
    strings: Partial<VbaUiStrings> | null;
    draft: string | null;
    error: string;
    editable: boolean;
}
export interface SideActions {
    select(module: string): void;
    open(module: string): void;
    input(name: string): void;
    commit(): void;
    revert(): void;
}
/** The side of the window: the Project Explorer above the Properties window. */
export declare function renderSide(state: SideState, t: VbaTranslate, actions: SideActions): TemplateResult<1>;
export interface Problem extends VbaDiagnosticEntry {
    module: VbaEditorModule;
}
/** The error list shows at most this many problems, then how many more there are. */
export declare const MAX_PROBLEMS = 200;
/** The label of a severity; an unknown one reads as an error. */
export declare const severityLabel: (severity: string, t: VbaTranslate) => string;
export declare function renderProblems(problems: readonly Problem[], t: VbaTranslate, open: (problem: Problem) => void): TemplateResult<1>;
