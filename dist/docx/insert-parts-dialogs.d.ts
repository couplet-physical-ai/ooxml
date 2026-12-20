import type { FormatDialog } from './font-dialog.js';
import { type InsertPartsHost } from './insert-parts-form.js';
export type { InsertPartsHost } from './insert-parts-form.js';
/** Insert > Signature Line > Signature Setup. */
export declare function createSignatureSetupDialog(host: InsertPartsHost): FormatDialog;
/** Insert > Quick Parts > Save Selection to Quick Part Gallery (and AutoText). */
export declare function createSaveQuickPartDialog(host: InsertPartsHost): FormatDialog;
