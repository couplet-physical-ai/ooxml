import type { VbaTranslate } from '../strings/index.js';
import type { VbaProcedureEntry } from '../types.js';
/** The objects the Object box lists after "(General)": each procedure's `object`, sorted. */
export declare function procedureObjects(procedures: readonly VbaProcedureEntry[]): string[];
/** The procedures of `object` (`''` is "(General)": the procedures that handle no object's event). */
export declare function proceduresOf(procedures: readonly VbaProcedureEntry[], object: string): VbaProcedureEntry[];
/** What the Procedure box shows for `entry`: an event handler without its `Object_` prefix. */
export declare function procedureLabel(entry: VbaProcedureEntry): string;
export interface CodeBarInput {
    procedures: readonly VbaProcedureEntry[];
    /** The procedure the caret is in, or null in the declarations. */
    current: VbaProcedureEntry | null;
    caret: {
        line: number;
        column: number;
    };
    readOnly: boolean;
    t: VbaTranslate;
    /** Go to a 1-based line. */
    reveal(line: number): void;
}
export declare function renderCodeBar(input: CodeBarInput): import("lit").TemplateResult<1>;
