import { type ReadVbaProjectOptions, type SaveVbaProjectResult, type VbaHostProduct, type VbaDocumentModule, type VbaProjectModel, type VbaProjectRead, type BasicDocumentKind, type VbaWorksheetModule } from 'ooxml-core/vba';
import type { VbaOfficeHost, VbaWorkerChannel, VbaWorkbookEvent, VbaWorksheetEvent } from 'ooxml-core/vba/run';
import { type BasicBytes } from './basic.js';
export interface VbaDocumentSessionOptions {
    readonly product: VbaHostProduct;
    readonly appName: string;
    readonly dialogs: HTMLElement | ShadowRoot;
    readonly notices: HTMLElement;
    readonly fileName: () => string;
    readonly locale: () => string;
    readonly readOnly: () => boolean;
    readonly onChange: () => void;
    readonly onNotice: (text: string) => void;
    readonly documentModules?: () => readonly VbaDocumentModule[];
    readonly worksheetModules?: () => readonly VbaWorksheetModule[];
    readonly onWorksheetModules?: (names: readonly string[], detached: boolean, missing?: readonly string[], editedOriginals?: readonly string[]) => void;
    /** Commit provisional document identities only after the first edit succeeded. */
    readonly onProjectCreated?: () => void;
    /** Stage host references before renaming. The returned commit runs only on success. */
    readonly prepareModuleRename?: (module: string, name: string, procedures: readonly string[]) => (() => void) | undefined;
    readonly startWorker?: () => VbaWorkerChannel | Promise<VbaWorkerChannel>;
    readonly officeHost?: (signal: AbortSignal, basic?: boolean) => VbaOfficeHost | Promise<VbaOfficeHost>;
}
/** Owns VBA edits and consent for exactly one open document. */
export declare class VbaDocumentSession {
    #private;
    private readonly options;
    constructor(options: VbaDocumentSessionOptions);
    load(bytes: Uint8Array | ArrayBuffer, options?: ReadVbaProjectOptions): Promise<void>;
    loadResult(readProject: () => Promise<VbaProjectRead>): Promise<void>;
    /** ProductVba creates a fresh session for an imported OpenDocument. */
    bindBasic(kind: BasicDocumentKind, source: BasicBytes): void;
    chooseBasicCopy(): Promise<false | {
        basicModules?: {
            source: Uint8Array;
            modules: readonly Required<import("ooxml-core/vba/run").BasicModuleSelection>[];
        };
    } | undefined>;
    chooseBasic(command: 'macros' | 'editor'): Promise<void>;
    get hasProjectChanges(): boolean;
    get editRevision(): number | undefined;
    /** A changed sheet list invalidates the Worker's document objects. Never compile or run
     * against an ambiguous binding. A refused edit can be undone without losing the project. */
    syncWorksheets(rebind?: boolean): void;
    /** Only the document data survives detachment. Consent and the runner never do. */
    get editedProject(): VbaProjectModel | undefined;
    /** The format loader rejected the project's package relationships. */
    block(): void;
    openMacros(): void;
    openEditor(module?: string, line?: number): void;
    /** Disabled, unassigned and ambiguous shortcuts leave the grid command untouched. */
    macroShortcut(key: string): string | undefined;
    /** Only offer procedures the open Excel session can resolve without ambiguity. */
    buttonMacros(): readonly string[] | undefined;
    /** Resolve only macros listed by this project. Never evaluate an assignment as code. */
    runAssignedMacro(name: string): boolean;
    get workbookEventsEnabled(): boolean;
    /** Wait for a pending cell commit and its change handlers before saving or closing.
     * A command belongs only to the project that was active when it started. */
    workbookEvent(action: VbaWorkbookEvent): Promise<boolean>;
    /** Keep consecutive edits in order while the worker loads. Drop work from a prior
     * document or a disabled project and never feed a macro's own writes back to it. */
    worksheetEvent(action: VbaWorksheetEvent): void;
    refresh(): void;
    save(bytes: Uint8Array, options?: ReadVbaProjectOptions, recovery?: boolean): Promise<SaveVbaProjectResult>;
    /** The core presentation writer applies this project before any encryption. */
    preparePresentationSave(macroEnabled: boolean, recovery: boolean, extension?: string): Promise<Uint8Array<ArrayBuffer> | undefined>;
    preparePresentationEdit(macroEnabled: boolean, recovery: boolean, extension?: string): Promise<{
        vbaProject: Uint8Array<ArrayBuffer>;
        vbaBindings(current: Uint8Array | null, replacement: Uint8Array): {
            renames: ReadonlyMap<string, string>;
            commit(): void;
        };
    } | undefined>;
    macroSecurity(): void;
    dispose(): void;
}
