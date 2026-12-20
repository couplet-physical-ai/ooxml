import type { PendingMediaPart } from 'ooxml-core/docx';
import { Plugin } from 'prosemirror-state';
import { type EditorLocale } from './localization.js';
export interface PictureCopyHost {
    media(partName: string): Uint8Array | undefined;
    newMediaPartName(contentType: string): string;
    stageMedia(partName: string, part: PendingMediaPart): void;
    pendingMedia: Map<string, PendingMediaPart>;
    locale(): EditorLocale;
    reportError(error: Error): void;
}
export declare function pictureCopyPlugin(host: PictureCopyHost): Plugin;
