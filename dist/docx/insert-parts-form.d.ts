import type { Block, GlossaryEntry, SignatureLineSpec, WebVideoSpec } from 'ooxml-core/docx';
import type { DocumentPropertySet } from 'ooxml-core/opc';
import type { FormatDialog } from './font-dialog.js';
import type { OnlineVideoSearchProvider } from './online-video-search.js';
import type { EditorLocale } from './localization.js';
/** What the Quick Parts, Signature Line and Online Video dialogs need from the editor. */
export interface InsertPartsHost {
    editable(): boolean;
    focus(): void;
    glossary(): readonly GlossaryEntry[];
    /** Adds an entry, replacing one with the same name, gallery and category. */
    saveGlossaryEntry(entry: GlossaryEntry): void;
    removeGlossaryEntry(key: string): void;
    insertEntry(entry: GlossaryEntry): void;
    selectionBlocks(): Block[] | undefined;
    /** Building blocks are written to the glossary part, which a shared document does not take. */
    glossaryLocked(): boolean;
    /** Whether the host keeps building blocks shared by every document. */
    sharedGlossaryAvailable(): boolean;
    /** The shared building blocks, as last read from the host's store. */
    sharedGlossary(): readonly GlossaryEntry[];
    /** Re-reads the shared building blocks. */
    loadSharedGlossary(): Promise<void>;
    saveSharedEntry(entry: GlossaryEntry): void;
    removeSharedEntry(key: string): void;
    /** Tells the user why a command did nothing. */
    report(message: string): void;
    insertSignatureLine(spec: SignatureLineSpec): void;
    insertWebVideo(spec: WebVideoSpec): void;
    onlineVideoHosts(): readonly string[];
    /** The host's video search for Insert > Online Video; none by default. */
    onlineVideoSearch(): OnlineVideoSearchProvider | undefined;
    properties(): DocumentPropertySet;
    insertField(instr: string, result: string): void;
}
export interface Form {
    title: string;
    className: string;
    content: HTMLElement[];
    ok: HTMLButtonElement;
    cancel: HTMLButtonElement;
    /** Fills the fields; returns false when the dialog cannot open now. */
    reset(locale: EditorLocale): boolean;
    /** Whether the OK button is enabled. */
    valid(): boolean;
    /** Applies the dialog; true closes it. */
    apply(): boolean;
    /** The control that takes focus when the dialog opens. */
    first: HTMLElement;
    /** Fields whose change re-validates. */
    inputs: HTMLElement[];
}
/** One modal dialog from a form spec: shell, localisation, dismissal and the OK and Cancel flow. */
export declare function formDialog(host: InsertPartsHost, form: Form): FormatDialog;
export declare function note(text: string): HTMLParagraphElement;
