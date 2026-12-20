/** Shared building blocks and the host interface of the File backstage pages. */
import type { FileRecovery } from '../../files/file-recovery.js';
import type { WorkbookProperties } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import type { CloudFileProvider, CloudOpenedFile } from 'ooxml-core/embedding';
import type { FileCommand } from '../events.js';
import type { SaveState } from '../title-bar.js';
import type { TemplateId } from 'ooxml-core/xlsx/ui';
import type { ShareHost } from './pages-share.js';
import type { ExcelRegionContext } from 'ooxml-core/xlsx/ui';
import type { ResolvedExcelCustomization } from '../customization.js';
import type { QuickAccessPreferences } from '../../chrome/quick-access.js';
export type CalculationMode = 'automatic' | 'manual';
/** Iterative calculation: maximum iterations and maximum change; undefined when off. */
export type IterationSettings = {
    count: number;
    delta: number;
} | undefined;
export interface EditorOptions {
    locale: string;
    theme: string;
    author: string;
    calculation: CalculationMode;
    iteration: IterationSettings;
    r1c1?: boolean;
    /** Trust Center: download missing fonts (the host's locked value, or the reader's choice). */
    allowFontDownloads?: boolean;
    /** The host set `googleFonts`, so the font download toggle is read-only. */
    fontDownloadsLocked?: boolean;
}
/** What the File view needs from the editor; every value is read when a page opens. */
export interface BackstageHost {
    recovery?: FileRecovery;
    quickAccess?: QuickAccessPreferences;
    refreshQuickAccess?(): void;
    readonly ctx: EditorContext;
    fileName(): string;
    saveState(): SaveState;
    fileCommand(command: FileCommand, fileName?: string): void;
    newFromTemplate(id: TemplateId): void;
    /** Cloud places File > Open offers besides this device. */
    fileProviders?(): readonly CloudFileProvider[];
    /** Opens a file the user picked in a cloud place (the host closes the backstage). */
    openCloudFile?(file: CloudOpenedFile): void;
    close(): void;
    options(): EditorOptions;
    setOption<K extends keyof EditorOptions>(key: K, value: EditorOptions[K]): void;
    /** Sets a workbook property (title, author, ...); an empty value clears it. */
    setProperty<K extends keyof WorkbookProperties>(key: K, value: WorkbookProperties[K]): void;
    passwordProtected?(): boolean;
    setPassword?(): Promise<void>;
    removePassword?(): void;
    hiddenActions(): readonly string[];
    setHiddenActions(ids: string[]): void;
    /** True for a command id the host hid (`hiddenActions` or a disabled capability). */
    isHidden?(id: string): boolean;
    /** File > Share; without it the page only shows its title. */
    share?: ShareHost;
    /** The host customisation: removed pages and host pages (`backstage.extraPages`). */
    customization?(): ResolvedExcelCustomization;
    /** The context of a host File tab page. */
    regionContext?(region: string): ExcelRegionContext;
}
export interface PageContext {
    host: BackstageHost;
    content: HTMLElement;
    t: EditorContext['t'];
    doc: Document;
}
export declare function heading(page: PageContext, text: string, level?: 'h2' | 'h3'): HTMLElement;
export declare function paragraph(page: PageContext, text: string, className?: string): HTMLElement;
export declare function primary(page: PageContext, label: string, run: () => void): HTMLButtonElement;
export declare function labelled(page: PageContext, label: string, control: HTMLElement): HTMLElement;
/** An action card: a title, a description and one button. */
export declare function card(page: PageContext, title: string, description: string, action: HTMLElement): HTMLElement;
export declare function facts(page: PageContext, rows: Array<[string, string]>): HTMLElement;
export declare function noteList(page: PageContext, notes: string[], empty: string): HTMLElement;
/** Runs a file command after closing the backstage, as Excel does. */
export declare const runFile: (page: PageContext, command: FileCommand, fileName?: string) => () => void;
