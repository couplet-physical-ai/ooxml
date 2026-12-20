import type { LocalAddIn } from 'ooxml-core/automation/add-ins';
import type { OfficeServiceText } from './office-service-dialog.js';
export declare function renderAddInDetails(addIn: LocalAddIn, t: OfficeServiceText): import("lit").TemplateResult<1>;
export declare function renderAddInConsent(addIn: LocalAddIn, previous: LocalAddIn | undefined, t: OfficeServiceText, options: {
    persistent: boolean;
    reason: string | undefined;
}): import("lit").TemplateResult<1>;
export declare function renderAddInConsentActions(addIn: LocalAddIn, previous: LocalAddIn | undefined, t: OfficeServiceText, actions: {
    confirm: () => void;
    cancel: () => void;
    busy: boolean;
}): import("lit").TemplateResult<1>;
