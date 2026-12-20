import type { OfficeSelectOption } from '../form/select.js';
export interface FindReplaceFields {
    replacement: string;
    replacementMaxlength: number;
    scope: string;
    scopeOptions: OfficeSelectOption[];
    matchCase: boolean;
    matchCaseDisabled: boolean;
    disabled: boolean;
    replaceDisabled: boolean;
    replaceAllDisabled: boolean;
    options(next: {
        replacement?: string;
        scope?: string;
        matchCase?: boolean;
    }): void;
    replace(mode: 'current' | 'all'): void;
}
/** Optional product-neutral Replace controls; matching, scopes and transactions belong to core. */
export declare function findReplaceFields(state: FindReplaceFields): import("lit").TemplateResult<1>;
