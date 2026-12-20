import { type SheetProtection } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare const PROTECT_ACTIONS: ReadonlyArray<readonly [allow: string, label: string, on: boolean]>;
export declare function openProtectSheet(ctx: EditorContext): Promise<SheetProtection | undefined>;
/** Review > Unprotect Sheet: asks for the password when the sheet has one. */
export declare function unprotectSheet(ctx: EditorContext): Promise<boolean>;
/** Review > Protect Workbook: locks the structure with an optional password, or unlocks it. */
export declare function toggleWorkbookProtection(ctx: EditorContext): Promise<boolean>;
