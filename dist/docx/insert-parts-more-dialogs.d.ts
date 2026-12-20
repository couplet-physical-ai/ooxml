import type { FormatDialog } from './font-dialog.js';
import { type InsertPartsHost } from './insert-parts-form.js';
/**
 * Insert > Quick Parts > Field...: a field name gives its code, which the Field codes box shows
 * and lets the user complete (switches, a formula); Preserve formatting during updates adds
 * `\* MERGEFORMAT`, on by default as in Word.
 */
export declare function createFieldDialog(host: InsertPartsHost): FormatDialog;
/** Insert > Online Video: an embed code or address, checked against the host's allow-list. */
export declare function createOnlineVideoDialog(host: InsertPartsHost): FormatDialog;
