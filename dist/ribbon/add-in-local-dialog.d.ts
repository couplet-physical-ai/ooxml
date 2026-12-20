import type { AddInIssue, LocalAddIn } from 'ooxml-core/automation/add-ins';
import type { OfficeServiceText } from '../dialog/office-service-dialog.js';
export declare function addInIssueLabel(issue: AddInIssue, t: OfficeServiceText): string;
export declare function addInIssueLabels(manifest: LocalAddIn['manifest'], t: OfficeServiceText): string[];
export declare function addInConsent(preview: LocalAddIn, previous: LocalAddIn | undefined, t: OfficeServiceText): {
    description: string;
    permissions: string[];
    origins: string;
    update: string | undefined;
};
