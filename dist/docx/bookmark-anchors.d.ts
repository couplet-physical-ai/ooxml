import type { Paragraph, TextRun } from 'ooxml-core/docx';
import { type ParagraphAnchors, type TextAnchor } from 'ooxml-core/docx/ui';
import type { Fragment, Node as ProseMirrorNode } from 'prosemirror-model';
import { PluginKey, type Plugin } from 'prosemirror-state';
export declare const BOOKMARK_ANCHORS = "bookmarkAnchors";
export declare const bookmarkAnchorsKey: PluginKey<any>;
/**
 * The editor anchors of a model paragraph whose editor content is `content`: its anchors, and a
 * range around the whole paragraph for each name in `bookmarks` that has none (code that names a
 * bookmark without placing it, such as a table of contents entry).
 */
export declare function editorBookmarkAnchors(paragraph: Paragraph, content: Fragment | readonly ProseMirrorNode[]): TextAnchor[] | null;
/**
 * Builds a paragraph node from `paragraph` with its bookmark anchors, recording them as current
 * when they are the model's own (not a whole-paragraph range made up for a name without one).
 */
export declare function paragraphNodeWithBookmarks(paragraph: Paragraph, children: readonly ProseMirrorNode[], create: (bookmarkAnchors: TextAnchor[] | null) => ProseMirrorNode): ProseMirrorNode;
/**
 * The model anchors of a paragraph node with these runs. Anchors the bookmark plugin did not keep
 * up to date (an editor without it) are those of `previous`, which the writer then moves by a
 * text diff.
 */
export declare function modelBookmarkAnchors(node: ProseMirrorNode, runs: readonly TextRun[], previous: Paragraph | undefined): ParagraphAnchors | undefined;
/** Whether a node's anchors are those of `previous` (their offsets compared in model units). */
export declare function sameBookmarkAnchors(previous: Paragraph, node: ProseMirrorNode, runs: readonly TextRun[]): boolean;
/**
 * Keeps bookmarks with their text through every edit, undo and redo, and brings back a bookmark
 * cut with its text where that text is pasted.
 */
export declare function bookmarkAnchorsPlugin(): Plugin;
