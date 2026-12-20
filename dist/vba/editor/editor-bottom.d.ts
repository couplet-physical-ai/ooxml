import type { VbaTranslate } from '../strings/index.js';
import type { EditorDebugger } from './debugger.js';
import { type Problem } from './editor-panels.js';
export type BottomTab = 'immediate' | 'errors' | 'locals' | 'watches' | 'breakpoints';
export interface BottomState {
    debug: EditorDebugger | null;
    tab: BottomTab;
    open: boolean;
    problems: readonly Problem[];
    /** Why the Immediate window cannot evaluate statements here (empty when it can). */
    immediateReason: string;
}
export interface BottomActions {
    select(tab: BottomTab): void;
    toggle(): void;
    clear(): void;
    open(problem: Problem): void;
    openLine(module: string, line: number): void;
    immediateKey(event: KeyboardEvent): void;
}
export declare function renderBottom(state: BottomState, t: VbaTranslate, actions: BottomActions): import("lit").TemplateResult<1>;
