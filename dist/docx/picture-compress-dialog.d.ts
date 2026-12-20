import type { DocumentModel } from 'ooxml-core/docx';
import type { FormatDialog } from './font-dialog.js';
import type { EditorLocale } from './localization.js';
import { type PictureCompressHost } from './picture-compress.js';
export interface PictureCompressDialogHost extends PictureCompressHost {
    canEdit(): boolean;
    protection(): DocumentModel['protection'];
    locale(): EditorLocale;
    restoreFocus(): void;
}
export declare function createPictureCompressDialog(host: PictureCompressDialogHost): FormatDialog;
