import type { FileRecovery } from '../files/file-recovery.js';
import type { CloudFileProvider, DocumentStorage } from 'ooxml-core/embedding';
/**
 * The editor's state and the `EditorContext` every UI module receives: the workbook and its edit
 * session, the active sheet and selection, the command and dialog registries, and the public
 * event plumbing. The element (component.ts) owns one EditorCore; the shell (editor-shell.ts)
 * builds the DOM around it.
 */
import { type EditSession, type ImageProvider, type Workbook, type XlsxLoadLimits } from 'ooxml-core/xlsx';
import { type CommandRegistry } from 'ooxml-core/xlsx/ui';
import type { EditorContext, SelectionModel } from 'ooxml-core/xlsx/ui';
import { type DialogRegistry } from 'ooxml-core/xlsx/ui';
import { DirtyState } from 'ooxml-core/xlsx/ui';
import { type EditorLocale } from 'ooxml-core/xlsx/ui';
import type { CalculationMode } from './backstage/index.js';
import type { SurfaceHostActions } from './surface-actions.js';
import { CalcPreparation } from './calc-preparation.js';
import { XlsxWebfonts } from './webfonts.js';
import { XlsxHostFonts } from './host-fonts.js';
import { type XlsxCollaboration } from './collaboration.js';
import type { EditorThemeMode, XlsxTheme } from './theme/index.js';
import type { ExcelCustomization } from 'ooxml-core/xlsx/ui';
import { ProductVba } from '../vba/product.js';
import { type ResolvedExcelCustomization } from './customization.js';
/** What the shell exposes back to the core (filled in when the element connects). */
export interface ShellHooks {
    render(): void;
    toast(message: string, kind?: 'info' | 'warning' | 'error'): void;
    relocalize(): void;
}
export declare class EditorCore {
    #private;
    readonly host: HTMLElement;
    readonly vba: ProductVba;
    vbaNotices?: HTMLElement;
    recovery?: FileRecovery;
    workbook: Workbook | undefined;
    session: EditSession | undefined;
    activeSheet: number;
    /**
     * Effective: the host's `readOnly`, a collaboration `viewer` role, or `capabilities.edit` off.
     * Each lock is kept on its own, so lifting one never lifts another.
     */
    readOnly: boolean;
    /** The host's `customization` object, as given, and its resolution. */
    customizationInput: ExcelCustomization | null;
    customization: ResolvedExcelCustomization;
    locale: EditorLocale;
    authorName: string;
    fileName: string;
    theme: EditorThemeMode;
    showToolbar: boolean;
    showFormulaBar: boolean;
    /** Replace and Replace All check data validation (`validateReplace`); Excel's do not. */
    validateReplace: boolean;
    themeColors: Partial<XlsxTheme>;
    appliedThemeVars: string[];
    hiddenActions: string[];
    loadGeneration: number;
    /** Counts the files shown; an edited copy of the open one (`replaceContent`) is the same file. */
    fileGeneration: number;
    /** Counts the edits, so content read meanwhile is never shown over one (`replaceContent`). */
    revision: number;
    loading: boolean;
    savePassword: string | undefined;
    /** Retain the need for encryption, never the password used to open the file. */
    openedEncrypted: boolean;
    shell: ShellHooks | undefined;
    /** Host callbacks that stand in for dialogs when the editor mounts without application UI. */
    surfaceActions: SurfaceHostActions;
    /** Where File > Save and Open go instead of a download and the file picker (`storage`). */
    storage: DocumentStorage | undefined;
    /**
     * The storage of the workbook opened from a cloud place (File > Open > OneDrive): Save and
     * Save As go there instead of `storage`, until another workbook is shown.
     */
    fileStorage: DocumentStorage | undefined;
    /** Cloud places File > Open offers next to "This device" (`fileProviders`). */
    fileProviders: readonly CloudFileProvider[];
    imageProvider: ImageProvider | undefined;
    private readonly calculationProviders;
    /** The validation failure of the cell edit in progress; cleared once the draft changes or ends. */
    editError: {
        message: string;
        text: string;
    } | null;
    readonly selection: SelectionModel;
    readonly commands: CommandRegistry;
    readonly dialogs: DialogRegistry;
    readonly dirty: DirtyState;
    readonly ctx: EditorContext;
    /** Co-editing over `ooxml-core/collab`; undo and redo go through it while shared. */
    readonly collab: XlsxCollaboration;
    /** Builds the formula graph in idle time after a workbook opens. */
    readonly calcPreparation: CalcPreparation;
    /** The `googleFonts` webfont fallback (off unless the host sets it). */
    readonly webfonts: XlsxWebfonts;
    limits: XlsxLoadLimits | undefined;
    /** The host's `fonts`: font files registered before a loaded workbook is first shown. */
    readonly hostFonts: XlsxHostFonts;
    private gridController;
    private readonly modelListeners;
    private stopSession;
    private renderQueued;
    private lastSelection;
    private selectionSheet;
    private selectionAddress;
    private readonly sheetSelections;
    /** The worksheet object on screen, to notice sheets inserted, moved or deleted around it. */
    private shownSheet;
    private moduleSheets;
    /** Automatic or manual calculation: the workbook's own mode (`calcPr calcMode`). */
    get calculation(): CalculationMode;
    constructor(host: HTMLElement);
    private createContext;
    /** Debounced refresh of the ribbon, title bar and status bar. */
    requestRender(): void;
    /** The zoom of the shown sheet, in percent: the grid's own when it is mounted. */
    get zoom(): number;
    notifyModel(change: unknown): void;
    /**
     * Replaces the workbook (load, new, template, property), with a fresh edit session. The
     * calculation the workbook asks for on open runs first, unless the caller already ran it
     * (`calculate` false: a file opened through the workbook worker). With `sameFile` the workbook is
     * an edited copy of the open one: what belongs to the file stays, it has unsaved changes, and the
     * grid keeps its scroll position.
     */
    setWorkbook(workbook: Workbook | undefined, { calculate, sameFile }?: {
        calculate?: boolean;
        sameFile?: boolean;
    }): boolean;
    /** Calculates a freshly opened workbook; true when the time or work limit stopped it. */
    private calculateInitialWorkbook;
    private createSession;
    private onSessionChange;
    setActiveSheet(index: number, force?: boolean): void;
    /**
     * After an edit that inserted, moved or deleted sheets: keep showing the same worksheet at its
     * new index, or, when it was deleted, switch to the nearest visible sheet (always announcing
     * `sheet-change` and restoring that sheet's selection, even when the index is unchanged).
     */
    private followShownSheet;
    /** Text width for the core's automatic row heights, from the grid's canvas measurer. */
    private measureText;
    /** Iterative calculation as the workbook stores it (`calcPr iterate`); undefined when off. */
    get iteration(): {
        count: number;
        delta: number;
    } | undefined;
    /**
     * Turns iterative calculation on (with its maximum iterations and maximum change) or off
     * (`undefined`) and recalculates, so circular references settle or are reported again. The core
     * session has no undoable setter for this yet, so it is not an undo step; it marks the workbook
     * as changed so it is saved.
     */
    setIterativeCalculation(next: {
        count: number;
        delta: number;
    } | undefined): void;
    /** Switches automatic or manual calculation on the live session (one undo step, saved). */
    setCalculation(mode: CalculationMode): void;
    setLocale(value: string): void;
    private relocalize;
    /** True for a command the host hid: `hiddenActions`, or a disabled capability's. */
    isHidden(id: string): boolean;
    /** Replaces the customisation; false when it is the same object. */
    setCustomization(value: ExcelCustomization | null): boolean;
    /** The host's switch, as the host set it (the `read-only` attribute reflects it). */
    get hostReadOnly(): boolean;
    /** The host's switch. Turning it off never lifts a `viewer` role or `capabilities.edit`. */
    setReadOnly(readOnly: boolean): boolean;
    /** Set while the open file is read-only (a cloud file the user cannot edit); the stricter wins. */
    setFileReadOnly(locked: boolean): boolean;
    /** Set by sharing while the role is `viewer`; independent of the host's switch. */
    setRoleReadOnly(locked: boolean): boolean;
}
