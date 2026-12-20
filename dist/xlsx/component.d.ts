/**
 * `<xlsx-editor>`: the properties, attributes and lifecycle. Methods are in element-api.ts, state
 * in editor-core.ts and the DOM in editor-shell.ts.
 */
import type { ImageProvider, Workbook } from 'ooxml-core/xlsx';
import type { RibbonAddInTab } from '../ribbon/add-in-tabs.js';
import { XlsxEditorApi } from './element-api.js';
import type { CloudFileProvider } from 'ooxml-core/embedding';
import type { XlsxEditorEventMap, XlsxEditorMode } from './events.js';
import type { XlsxCollaborationOptions } from './collaboration-types.js';
import type { EditorLocale, EditorLocaleInput, ExcelCustomization } from 'ooxml-core/xlsx/ui';
import { type EditorThemeMode, type XlsxTheme } from './theme/index.js';
/** Theme tokens, applied to the host as `--xve-<kebab-key>` custom properties. */
export type XlsxThemeColors = Partial<XlsxTheme>;
type Listener<K extends keyof XlsxEditorEventMap> = (this: XlsxEditorElement, event: CustomEvent<XlsxEditorEventMap[K]>) => unknown;
/** Typed event overloads (redeclaring hides the inherited ones, so the DOM map is repeated). */
export interface XlsxEditorElement {
    addEventListener<K extends keyof XlsxEditorEventMap>(type: K, listener: Listener<K>, options?: boolean | AddEventListenerOptions): void;
    addEventListener<K extends keyof HTMLElementEventMap>(type: K, listener: (this: XlsxEditorElement, event: HTMLElementEventMap[K]) => unknown, options?: boolean | AddEventListenerOptions): void;
    addEventListener(type: string, listener: EventListenerOrEventListenerObject, options?: boolean | AddEventListenerOptions): void;
    removeEventListener<K extends keyof XlsxEditorEventMap>(type: K, listener: Listener<K>, options?: boolean | EventListenerOptions): void;
    removeEventListener<K extends keyof HTMLElementEventMap>(type: K, listener: (this: XlsxEditorElement, event: HTMLElementEventMap[K]) => unknown, options?: boolean | EventListenerOptions): void;
    removeEventListener(type: string, listener: EventListenerOrEventListenerObject, options?: boolean | EventListenerOptions): void;
}
export declare class XlsxEditorElement extends XlsxEditorApi {
    static get observedAttributes(): readonly string[];
    private shell;
    private disposeSurface;
    private addIns;
    private stopAddIns;
    private leaving;
    connectedCallback(): void;
    /**
     * Applies the attribute as it is now: a change made inside another element reaction is reported
     * late, after newer writes, and its own value would undo them.
     */
    attributeChangedCallback(name: string): void;
    disconnectedCallback(): void;
    /** Interface language: `en`, `fr`, `de`, `es`, `zh-CN` (any tag mapping to one). */
    get locale(): EditorLocale;
    set locale(value: EditorLocaleInput);
    get readOnly(): boolean;
    /** True when the workbook cannot be edited: this switch, a `viewer` role or `capabilities.edit` off. */
    set readOnly(value: boolean);
    /**
     * `edit` or `view`, Excel's Editing / Viewing switch. Setting it sets the host's `readOnly`
     * switch, so `view` always applies and `edit` stays `view` while a `viewer` role, a read-only
     * file or `capabilities.edit` holds the workbook. Each effective change fires `mode-change`.
     */
    get mode(): XlsxEditorMode;
    set mode(mode: XlsxEditorMode);
    /**
     * The host customisation (`ExcelCustomization`): `capabilities`, `ribbon.hiddenTabs`,
     * `backstage.extraPages` and `contextMenu.extraCommands`. Applied when the object identity changes, so keep it stable;
     * `null` restores the defaults.
     */
    get customization(): ExcelCustomization | null;
    set customization(value: ExcelCustomization | null | undefined);
    /**
     * Cloud places (OneDrive, or a host's own) File > Open offers next to "This device". A workbook
     * opened from one saves back to its file through the provider's storage until another
     * workbook is shown. Empty (the default) keeps File > Open as it was.
     */
    get fileProviders(): readonly CloudFileProvider[];
    set fileProviders(value: readonly CloudFileProvider[] | null | undefined);
    /** Host provider for IMAGE formulas. Unset by default. Changes apply on the next calculation. */
    get imageProvider(): ImageProvider | undefined;
    set imageProvider(value: ImageProvider | undefined);
    /** Shown in the title bar and used by Save and Download. Default `Book1.xlsx`. */
    get fileName(): string;
    set fileName(value: string);
    /** Author recorded on new comments. Default `Author`. */
    get authorName(): string;
    set authorName(value: string);
    /**
     * Check data validation when Replace and Replace All (the Find and Replace dialog and the
     * `workflows.find` operations) write a value, and leave cells it refuses unchanged. Default
     * false: like Excel, Replace does not apply data validation. A call can override it.
     */
    get validateReplace(): boolean;
    set validateReplace(value: boolean);
    /** `light`, `dark` or `auto` (default, inherits the Office scope and system appearance). */
    get theme(): EditorThemeMode;
    set theme(value: EditorThemeMode);
    get showToolbar(): boolean;
    set showToolbar(value: boolean);
    get showFormulaBar(): boolean;
    set showFormulaBar(value: boolean);
    /** Token overrides applied inline as `--xve-*` custom properties. */
    get themeColors(): XlsxThemeColors;
    set themeColors(value: XlsxThemeColors | undefined);
    /** Command ids the ribbon, menus, Tell me and shortcuts leave out. */
    get hiddenActions(): string[];
    set hiddenActions(value: readonly string[]);
    /**
     * Tabs a host adds after Excel's own, as an Office add-in does. Each command runs its `run`
     * callback and dispatches `office-ribbon-add-in` (`{ tab, command }`) from the editor.
     */
    get ribbonAddIns(): readonly RibbonAddInTab[];
    set ribbonAddIns(value: readonly RibbonAddInTab[]);
    /** The open workbook model, or null. Assigning one shows it with a fresh undo history. */
    get workbook(): Workbook | null;
    set workbook(value: Workbook | null);
    /** Unsaved changes since the last load, save or `markClean()`. */
    get dirty(): boolean;
    /**
     * Shares the open workbook in a room while set: a workbook opened later joins the same room
     * (the room's content wins when it already has a workbook); `null` leaves it. A window joining
     * an existing room still needs a workbook open (`newWorkbook()` is enough).
     */
    get collaboration(): XlsxCollaborationOptions | null;
    set collaboration(value: XlsxCollaborationOptions | null | undefined);
    get activeSheet(): number;
    set activeSheet(index: number);
}
declare global {
    interface HTMLElementTagNameMap {
        'xlsx-editor': XlsxEditorElement;
    }
}
/** Registers `<xlsx-editor>` once; a no-op without a DOM (server rendering). */
export declare const defineXlsxEditor: import("../index.js").Definer;
export {};
