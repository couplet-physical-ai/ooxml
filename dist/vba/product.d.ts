import type { BasicDocumentKind, ReadVbaProjectOptions, VbaProjectModel, VbaProjectRead } from 'ooxml-core/vba';
import type { VbaWorksheetEvent } from 'ooxml-core/vba/run';
import { type VbaProductCommand } from './commands.js';
import type { VbaDocumentSessionOptions } from './session/index.js';
export { VBA_PRODUCT_COMMAND, requestVbaCommand, type VbaProductCommand } from './commands.js';
type Source = ({
    readonly bytes: () => Promise<Uint8Array | ArrayBuffer> | Uint8Array | ArrayBuffer;
    readonly basic?: BasicDocumentKind;
} | {
    readonly read: () => Promise<VbaProjectRead>;
}) & {
    readonly options?: ReadVbaProjectOptions;
    readonly suspicious?: boolean;
};
/** A small product entry point. The macro editor, project codec and runner load on demand. */
export declare class ProductVba {
    #private;
    readonly element: HTMLElement;
    private readonly options;
    constructor(element: HTMLElement, options: () => VbaDocumentSessionOptions | null);
    get enabled(): boolean;
    /** Replacing the document always discards its consent and stops its worker. */
    document(source?: Source, showTrust?: boolean): void;
    mount(): void;
    /** Only an explicit spreadsheet Save As may request an unsigned Basic copy. */
    chooseBasicCopy(): Promise<false | {
        basicModules?: {
            source: Uint8Array;
            modules: readonly Required<import("ooxml-core/vba/run").BasicModuleSelection>[];
        };
        current: () => boolean;
    } | undefined>;
    buttonMacros(): readonly string[] | undefined;
    /** A button press never starts a session or queues a run behind a consent prompt. */
    runAssignedMacro(name: string): boolean;
    macroShortcut(key: string): string | undefined;
    syncWorksheets(): void;
    /** An editor action alone never opens a session or grants consent. */
    worksheetEvent(action: VbaWorksheetEvent): void;
    /** Only an editor's explicit Save or Save As can raise workbook save events.
     * A delayed storage result may never enter another session or revision. */
    beginWorkbookSave(saveAsUI: boolean): Promise<false | undefined | ((success: boolean) => Promise<void>)>;
    beforeWorkbookClose(): Promise<boolean> | boolean;
    open(command: VbaProductCommand): Promise<void>;
    save(input: Uint8Array | Promise<Uint8Array>, recovery?: boolean): Promise<Uint8Array>;
    /** Concurrent exports may have different container kinds. */
    extensionOf(bytes: Uint8Array): string | undefined;
    get savedExtension(): string | undefined;
    get hasProjectChanges(): boolean;
    /** A serialization can outlive the VBA write itself, particularly while encrypting.
     * Restoring the same pending draft in a mounted editor preserves its identity. */
    saveCheckpoint(): () => void;
    get removesSignature(): boolean;
    /** Keep the project and revision together across the copy prompt and encryption. */
    binaryProjectEdit(host: 'excel' | 'word'): {
        project: VbaProjectModel;
        current: () => boolean;
    } | undefined;
    preparePresentationSave(macroEnabled: boolean, recovery: boolean, extension?: string): Promise<Uint8Array<ArrayBuffer> | undefined>;
    preparePresentationEdit(macroEnabled: boolean, recovery: boolean, extension?: string): Promise<{
        vbaProject: Uint8Array<ArrayBuffer>;
        vbaBindings(current: Uint8Array | null, replacement: Uint8Array): {
            renames: ReadonlyMap<string, string>;
            commit(): void;
        };
    } | undefined>;
    dispose(): void;
    destroy(): void;
}
type PresentationVbaOptions = Omit<VbaDocumentSessionOptions, 'product' | 'appName' | 'dialogs' | 'notices'>;
type PresentationVbaSource = {
    readonly bytes: Uint8Array | ArrayBuffer;
    readonly macroEnabled: boolean;
    readonly suspicious?: boolean;
};
/** Hosts the same VBA session in the suite and in a PowerPoint binding. */
export declare function createPresentationVba(host: HTMLElement, options: PresentationVbaOptions): {
    document(source?: PresentationVbaSource): void;
    save(serialize: (format: 'pptx' | 'pptm') => Promise<Uint8Array>): Promise<Uint8Array<ArrayBufferLike>>;
    saveMacroCopy: (bytes: Uint8Array) => Promise<Uint8Array<ArrayBufferLike>>;
    savedExtension: () => string | undefined;
    dispose(): void;
};
