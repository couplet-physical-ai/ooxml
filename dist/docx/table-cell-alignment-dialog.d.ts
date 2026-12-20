import type { TableCell } from 'ooxml-core/docx';
import type { tablePropertiesContext } from './table-properties.js';
/** Exposes editable alignments without normalizing untouched imported or mixed values. */
export declare function createCellAlignmentField(): {
    element: HTMLFieldSetElement;
    load(context: NonNullable<ReturnType<typeof tablePropertiesContext>>): void;
    patch(): TableCell['verticalAlign'] | null | undefined;
};
