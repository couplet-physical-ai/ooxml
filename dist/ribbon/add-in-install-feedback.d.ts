import type { LocalAddIn } from 'ooxml-core/automation/add-ins';
import type { OfficeServiceText } from '../dialog/office-service-dialog.js';
import type { AddInDialogHost } from './add-in-dialog.js';
export declare function addInInstallFeedback(host: AddInDialogHost, addIn: LocalAddIn, t: OfficeServiceText): boolean;
