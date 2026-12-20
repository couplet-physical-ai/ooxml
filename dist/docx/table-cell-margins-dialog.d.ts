import { type TableCellMargins } from 'ooxml-core/docx';
import type { tablePropertiesContext } from './table-properties.js';
/** Selected-cell overrides stay separate from the table's defaults and untouched mixed values. */
export declare function createCellMarginFields(onChange: () => void): {
    element: HTMLFieldSetElement;
    load(context: NonNullable<ReturnType<typeof tablePropertiesContext>>): void;
    valid(): boolean;
    patch(): TableCellMargins | null | undefined;
};
