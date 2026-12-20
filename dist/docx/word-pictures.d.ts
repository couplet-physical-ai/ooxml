import { type InlineImage, type PendingMediaPart } from 'ooxml-core/docx';
import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
interface PictureHost {
    view(): EditorView | undefined;
    contentWidth(): number;
    newMediaPartName?(type: string): string;
    stageMedia?(name: string, part: PendingMediaPart): void;
}
/** Re-pasting with a different formatting choice reuses the first paste's media. */
export declare function stageWordPictures(view: EditorView, html: string, fallback?: Uint8Array): (InlineImage | undefined)[] | undefined;
/** Stage each image before the single text-and-picture transaction. The media
 * host supplies the same package names and collaboration transport as Insert. */
export declare function wordPicturesPlugin(host: PictureHost, pending: Map<string, PendingMediaPart>, paste: (view: EditorView, html: string, text: string, fallback?: Uint8Array) => void): Plugin;
export {};
