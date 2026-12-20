import type { FileRecovery } from '../files/file-recovery.js';
import { PROPERTY_FIELDS, type DocumentModel } from 'ooxml-core/docx';
import type { DocumentStats } from 'ooxml-core/docx';
import { type FileCommand } from './file-commands.js';
import type { BackstageOptions, BackstageOptionKey } from './backstage-options.js';
import type { ResolvedWordCustomization, WordRegionContext } from './customization.js';
import type { CloudFileProvider, CloudOpenedFile } from 'ooxml-core/embedding';
import type { EditorLocale } from './localization.js';
import type { QuickAccessPreferences } from '../chrome/quick-access.js';
/** What the File view needs from the editor; every value is read when a page opens. */
export interface BackstageHandlers {
    recovery?: FileRecovery;
    fileCommand(command: FileCommand, fileName?: string): void;
    close(): void;
    summary(): {
        fileName: string;
        extension?: 'docx' | 'docm' | 'dotx' | 'dotm';
        binaryCopyAvailable?: boolean;
        model: DocumentModel;
        words: number;
        stats: DocumentStats;
        saveState: string;
    };
    options(): BackstageOptions;
    manageAddIns?(): void;
    macrosDisabled?(): boolean;
    setOption(key: BackstageOptionKey, value: string): void;
    quickAccess?: QuickAccessPreferences;
    refreshQuickAccess?(): void;
    /** Sets a document property (title, author, tags...); an empty value clears it. */
    setProperty(key: (typeof PROPERTY_FIELDS)[number], value: string): void;
    /** True for a read-only document: Info shows the properties without letting them change. */
    readOnly?(): boolean;
    /** The ribbon element, for listing its commands on Customize Ribbon. */
    ribbon(): HTMLElement | undefined;
    hiddenActions(): readonly string[];
    setHiddenActions(ids: string[]): void;
    /** The host customisation: hidden pages and host pages (`backstage.extraPages`). */
    customization(): ResolvedWordCustomization;
    /** The context of a host page's region. */
    regionContext(region: string): WordRegionContext;
    /** The cloud places File > Open offers next to this device (`fileProviders`). */
    fileProviders(): readonly CloudFileProvider[];
    /** A file chosen in a cloud place: loads it and closes the File view. */
    openCloudFile(file: CloudOpenedFile): Promise<void>;
    locale(): EditorLocale;
    /** Check for Issues > Inspect Document: closes the File view and opens the Document Inspector. */
    inspectDocument?(): void;
}
export interface PageContext {
    handlers: BackstageHandlers;
    t(text: string): string;
    content: HTMLElement;
}
export declare function renderInfo({ handlers, t, content }: PageContext): void;
export declare function renderNew({ handlers, t, content }: PageContext): void;
export declare function renderOpen(context: PageContext): void;
export declare function renderSaveAs({ handlers, t, content }: PageContext): void;
export declare function renderPrint({ handlers, t, content }: PageContext): void;
export declare function renderExport({ handlers, t, content }: PageContext): void;
