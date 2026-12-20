import type { TableLook } from 'ooxml-core/docx';
import type { TableAutoFit } from 'ooxml-core/docx/ui';
import type { BorderPen, TableBorderPreset } from './table-border-commands.js';
export { syncTableControls } from './table-ribbon-state.js';
type SimpleTableKey = 'styles' | 'shading' | 'gridlines' | 'margins' | 'distributeRows' | 'distributeColumns' | 'repeat' | 'convert' | 'formula' | 'sort';
export type TableTabAction = {
    type: 'tableTab';
} & ({
    key: 'look';
    flag: keyof TableLook;
} | {
    key: 'select';
    value: 'cell' | 'row' | 'column' | 'table';
} | {
    key: 'autoFit';
    value: TableAutoFit;
} | {
    key: 'size';
    dimension: 'width' | 'height';
    value: number;
} | {
    key: 'align';
    vertical: 'top' | 'center' | 'bottom';
    horizontal: 'left' | 'center' | 'right';
} | {
    key: 'pen';
    property: keyof BorderPen;
    value: string;
} | {
    key: 'borders';
    value: TableBorderPreset;
} | {
    key: 'draw';
    value: 'paint' | 'draw' | 'erase';
} | {
    key: SimpleTableKey;
});
export declare function buildTablePanels(designPanel: HTMLElement, layoutPanel: HTMLElement): void;
