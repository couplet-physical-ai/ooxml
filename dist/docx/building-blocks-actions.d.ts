import type { EditorCore } from './editor-core.js';
import { type FindScope, type SearchOptions, type SearchStatus } from './search-controller.js';
/** What a host dialog gets to edit the link at the selection. The host draws the dialog. */
export interface HyperlinkRequest {
    /** The link target at the selection, or null when the selection is not a link. */
    readonly href: string | null;
    /** The selected text, which becomes the link text. */
    readonly text: string;
    /** Applies `href`; `text` replaces the selection (or inserts at the caret) when given. */
    apply(href: string, text?: string): boolean;
    remove(): boolean;
}
/** Find and replace over the document. Find works while read-only; replace needs edit permission. */
export interface FindReplaceRequest {
    readonly status: SearchStatus;
    readonly canReplace: boolean;
    /**
     * Without `scope`, searches the text being edited (the body, or an open header, footer or note).
     * With one, searches that Find In choice across the document's stories (`all`: the body,
     * headers and footers, footnotes, endnotes, comments and text boxes), opening a header, footer
     * or note on its match.
     */
    search(query: string, options?: SearchOptions, scope?: FindScope): SearchStatus;
    /** The Find In choices the document has (Main Document always), for a host's picker. */
    scopes(): Exclude<FindScope, 'all'>[];
    findNext(): boolean;
    findPrevious(): boolean;
    replaceOne(replacement: string): boolean;
    replaceAll(replacement: string): number;
}
/** A host picture picker hands the chosen file back through `insert`. */
export interface ImagePickerRequest {
    insert(file: File): Promise<boolean>;
}
/**
 * Host-owned workflows for the surface. Each is named like the PowerPoint building blocks'
 * `onOpen...` callbacks. A workflow without its callback reports as not enabled; the library never
 * mounts a dialog of its own in surface mode.
 */
export interface SurfaceHostActions {
    onOpenHyperlinkDialog?: ((request: HyperlinkRequest) => void) | undefined;
    onOpenFindReplace?: ((request: FindReplaceRequest) => void) | undefined;
    onOpenImagePicker?: ((request: ImagePickerRequest) => void) | undefined;
}
/** Enabled flags and openers for the host's link, find/replace and picture workflows. */
export declare function wordHostActionProps(core: EditorCore): {
    /** Which workflows the host supplied a callback for, whether or not they are usable now. */
    hostWorkflows: {
        hyperlink: boolean;
        findReplace: boolean;
        picture: boolean;
    };
    canInsertLink: boolean;
    canFindReplace: boolean;
    canInsertPicture: boolean;
    /** Opens the host's link dialog for the selection. Returns false when not enabled. */
    openHyperlinkDialog: () => boolean;
    /** Opens the host's find and replace workflow. Returns false when not enabled. */
    openFindReplace: () => boolean;
    /** Opens the host's picture picker. Returns false when not enabled. */
    openImagePicker: () => boolean;
};
