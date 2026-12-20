import type { Workbook } from 'ooxml-core/xlsx';
import { type PageContext } from './parts.js';
/** Edits known custom-property values while retaining unknown variants verbatim. */
export declare function customProperties(page: PageContext, workbook: Workbook): HTMLElement;
