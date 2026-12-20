/**
 * The view models a macro session hands the shared elements: the Macros dialog's list and the VBA
 * editor's project, built from the project model and the session's state. Pure functions.
 */
import type { VbaHostProduct, VbaProjectModel } from 'ooxml-core/vba';
import type { BasicVbaProject, VbaRunDiagnostic } from 'ooxml-core/vba/run';
import type { VbaTranslate } from '../strings/index.js';
import type { VbaDiagnosticEntry, VbaEditorProject, VbaMacrosModel } from '../types.js';
/** What the session allows right now, and why not. */
export interface VbaSessionAbility {
    /** Running is allowed: content was enabled (or the code is the user's own). */
    readonly canRun: boolean;
    /** Editing is allowed: a readable, unlocked project (or none yet), in an editable document. */
    readonly canEdit: boolean;
    /** Why running is not allowed, translated. */
    readonly runReason?: string;
    /** Why editing is not allowed, translated. */
    readonly editReason?: string;
}
/** The Macros dialog's model. */
export declare function macrosModel(project: VbaProjectModel | BasicVbaProject | null, ability: VbaSessionAbility, documentName: string): VbaMacrosModel;
/** The lines of a module's header (the editor shows the code after it). */
export declare const headerLines: (header: string) => number;
/** Compile problems of the last load, by module, in the editor's line numbers. */
export type VbaDiagnosticsByModule = ReadonlyMap<string, readonly VbaDiagnosticEntry[]>;
/** Maps a load's diagnostics (lines counted in the whole source) to the editor's lines. */
export declare function editorDiagnostics(diagnostics: readonly VbaRunDiagnostic[], headerOf: (module: string) => number): VbaDiagnosticsByModule;
/** The editor's project. A locked project lists nothing; without the right to edit it is read-only. */
export declare function editorProject(project: VbaProjectModel | BasicVbaProject | null, product: VbaHostProduct, ability: VbaSessionAbility, documentName: string, t: VbaTranslate, diagnostics?: VbaDiagnosticsByModule): VbaEditorProject;
