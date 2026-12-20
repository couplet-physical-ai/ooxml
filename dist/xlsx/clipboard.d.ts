import { type CellRange, type ClipboardPayload, type PasteRequest } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface ClipboardHost {
    ctx: EditorContext;
    /** The focus sink textarea (native copy/cut/paste events fire on it). */
    sink: HTMLTextAreaElement;
    isEditing(): boolean;
    /** Shows (or clears) the marching-ants marquee. */
    setMarquee(range: CellRange | undefined, sheet: number): void;
    /** Selects the pasted range. */
    selectRange(range: CellRange): void;
}
/** The range the marching ants run around (the copied or cut cells), on a sheet. */
export interface CopyMarquee {
    range: CellRange;
    sheet: number;
}
export interface GridClipboard {
    /**
     * Routes the native copy, cut and paste events of another focus target (the Page Layout view)
     * through this same clipboard (`accept` skips events, such as those of an editor inside it);
     * returns the detach function.
     */
    attach(target: EventTarget, accept?: (event: ClipboardEvent) => boolean): () => void;
    /** The marquee now shown, and a subscription to its changes (returns the unsubscribe function). */
    marquee(): CopyMarquee | undefined;
    onMarquee(listener: (marquee: CopyMarquee | undefined) => void): () => void;
    copy(cut: boolean): ClipboardPayload | undefined;
    prepareNativeCopy(cut: boolean): void;
    writeSystem(cut: boolean): Promise<boolean>;
    pasteSystem(mode?: PasteRequest): Promise<boolean>;
    paste(data: {
        html?: string;
        text?: string;
    }, mode?: PasteRequest): boolean;
    clearMarquee(): boolean;
    internal(): ClipboardPayload | undefined;
    destroy(): void;
}
export declare function createGridClipboard(host: ClipboardHost): GridClipboard;
