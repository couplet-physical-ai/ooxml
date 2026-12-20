import type { VbaEvaluationError } from 'ooxml-core/vba/run';
import type { VbaTranslate } from '../strings/index.js';
import { type EditorDebugger } from './debugger.js';
/** A failed evaluation in the reader's language; VBA's own errors keep their number and text. */
export declare function evaluationMessage(error: VbaEvaluationError, t: VbaTranslate): string;
/** The inspected frame is independent of the running frame. Only names are retained between pauses. */
export declare function renderInspector(debug: EditorDebugger, t: VbaTranslate, watched: boolean): import("lit").TemplateResult<1>;
