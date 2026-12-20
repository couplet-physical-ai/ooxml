import type { LocalAddIn } from 'ooxml-core/automation/add-ins';
import type { OfficeServiceText } from '../dialog/office-service-dialog.js';
import type { OpenAddInsOptions } from './add-in-dialog.js';
export declare function addInLauncher(options: OpenAddInsOptions, installed: ReadonlyMap<string, LocalAddIn>, t: OfficeServiceText): {
    pane: (addIn: LocalAddIn, source?: string | null) => {
        reason: string;
        url?: never;
        runtime?: never;
    } | {
        reason?: never;
        url: URL;
        runtime: import("./add-in-runtime-settings.js").OfficeAddInRuntime;
    };
    open: (addIn: LocalAddIn, source?: string, restoreFocus?: () => void) => Promise<void>;
    close: (id: string) => void;
};
