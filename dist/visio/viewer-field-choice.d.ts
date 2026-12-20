import type { VisioTextField } from 'ooxml-core/visio';
export declare const editableFieldFormats: () => {
    label: string;
    format: string;
}[];
export declare function populateExistingFields(select: HTMLSelectElement, fields: readonly VisioTextField[]): void;
export declare function populateExistingFormat(select: HTMLSelectElement, field: VisioTextField): void;
