import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type DecorationSet } from 'prosemirror-view';
import { type ParagraphListLabel } from 'ooxml-core/docx';
import type { ReviewDisplayMode } from './review-display.js';
import { type TextblockEdit } from './textblock-edit.js';
import { type Entry, type PassInputs } from './paragraph-style-attrs.js';
export type { PassInputs } from './paragraph-style-attrs.js';
export interface ParagraphStylePass {
    readonly doc: ProseMirrorNode;
    readonly set: DecorationSet;
}
interface PassState extends ParagraphStylePass {
    /** Every styled paragraph in document order. */
    readonly entries: Entry[];
    readonly labels: Map<string, ParagraphListLabel>;
}
export declare class ParagraphStyleRenderer {
    #private;
    /** Paragraphs whose display reads their content: a list label (its first run) or a section break. */
    contentSensitive: WeakSet<ProseMirrorNode>;
    project(node: ProseMirrorNode, mode: ReviewDisplayMode): import("ooxml-core/docx").ReviewFormattingProjection<import("ooxml-core/docx").Paragraph>;
    clear(): void;
    /** Every paragraph's decoration, from nothing but the caches. */
    full(doc: ProseMirrorNode, inputs: PassInputs): ParagraphStylePass;
    /**
     * The pass of `previous` with text typed, deleted or pasted inside one paragraph whose display
     * does not read its content: no paragraph's display changes, so the set is only mapped.
     */
    typed(previous: ProseMirrorNode, edit: TextblockEdit, doc: ProseMirrorNode): PassState | undefined;
    /**
     * The pass of `previous` after an edit that replaced a few top-level blocks, or `undefined`
     * when the edit reached too much of the document for that to be quicker than a full pass.
     */
    update(previous: ProseMirrorNode, doc: ProseMirrorNode, inputs: PassInputs): PassState | undefined;
}
