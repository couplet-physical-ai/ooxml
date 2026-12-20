import type { EditorView } from 'prosemirror-view';
import { type LinkTarget } from 'ooxml-core/docx/ui';
export type { LinkTarget } from 'ooxml-core/docx/ui';
export declare const linkRangeAt: (view: EditorView, pos: number) => {
    from: number;
    to: number;
    mark: import("prosemirror-model").Mark;
} | undefined;
export declare function linkAtSelection(view: EditorView): LinkTarget | undefined;
/**
 * Edit Hyperlink: a link made by a HYPERLINK field keeps its field and takes the new target in
 * its instruction, as Word's dialog does; any other link or selection takes a `w:hyperlink`.
 */
export declare function applyLink(view: EditorView, target: LinkTarget, displayText?: string): boolean;
/** Remove Hyperlink; a field's link is removed with its field, its text kept (Word's unlink). */
export declare function removeLink(view: EditorView): boolean;
/** Scrolls to the paragraph where bookmark `name` starts; returns whether one was found. */
export declare function goToBookmark(view: EditorView, name: string): boolean;
/** Bookmark names in document order, for the "Place in this document" list. */
export declare function bookmarkNames(view: EditorView): string[];
/**
 * Follows the link at `pos` like Word's Ctrl+Click: web and mail links open in a new tab,
 * internal links scroll to their bookmark. Returns whether a link was followed.
 */
export declare function followLinkAt(view: EditorView, pos: number): boolean;
