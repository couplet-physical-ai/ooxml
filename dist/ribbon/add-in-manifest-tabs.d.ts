import type { LocalAddIn } from 'ooxml-core/automation/add-ins';
import type { OfficeServiceText } from '../dialog/office-service-dialog.js';
import type { AddInDialogHost } from './add-in-dialog.js';
import type { addInLauncher } from './add-in-launch.js';
import type { syncInstalledRibbonTabs } from './add-in-tabs.js';
export declare const MANIFEST_TAB_PREFIX = "installed-add-in.";
export declare function addInManifestTabs(host: AddInDialogHost, installed: ReadonlyMap<string, LocalAddIn>, launcher: ReturnType<typeof addInLauncher>, t: OfficeServiceText, syncTabs?: typeof syncInstalledRibbonTabs): any;
