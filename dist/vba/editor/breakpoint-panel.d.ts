import type { VbaTranslate } from '../strings/index.js';
import { type EditorDebugger } from './debugger.js';
/** Every breakpoint with its condition; a run in progress keeps the ones it started with. */
export declare function renderBreakpoints(debug: EditorDebugger, t: VbaTranslate, open: (module: string, line: number) => void): import("lit").TemplateResult<1>;
