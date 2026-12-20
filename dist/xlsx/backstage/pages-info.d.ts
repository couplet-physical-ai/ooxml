/** File > Info: name and save state, compatibility notes, properties and workbook facts. */
import { type Workbook } from 'ooxml-core/xlsx';
import { type PageContext } from './parts.js';
type T = PageContext['t'];
/** Notes about what this editor does with the opened format (shown on Info and on load). */
export declare function formatNotes(workbook: Workbook, t: T): string[];
/** Notes about content that is kept but not shown or run as Excel would. */
export declare function contentNotes(workbook: Workbook, t: T): string[];
/** Every note for Info: the format notes, then what the loader reported. */
export declare function compatibilityNotes(workbook: Workbook, t: T): string[];
/** The `hiddenActions` id that removes the Protect Workbook card (and refuses its actions). */
export declare const ENCRYPT_COMMAND = "file.encrypt";
export declare function renderInfo(page: PageContext): void;
export {};
