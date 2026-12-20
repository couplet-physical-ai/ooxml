import type { FormatDialog } from './font-dialog.js';
import type { InsertPartsHost } from './insert-parts-form.js';
/**
 * Insert > Quick Parts > Building Blocks Organizer: the document's own entries and, when the host
 * keeps them, the building blocks shared by every document (Word's Building Blocks.dotx), each
 * labelled with where it is stored.
 */
export declare function createBuildingBlocksDialog(host: InsertPartsHost): FormatDialog;
