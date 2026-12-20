import { type Transaction } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type Block, type DocumentModel, type ReplaceFormatPatch } from 'ooxml-core/docx';
import { type FindOptions, type FindScope, type FindStory } from 'ooxml-core/docx/ui';
import { type DocumentMatch } from './search-document.js';
import type { ReplacementTarget } from './search-document.js';
/** One searchable unit: a story, one text box, or one comment of the Comments story. */
export interface SearchUnit {
    readonly story: FindStory;
    /** The unit's identity: the story key, `textBox:<pos>` or `<story key>/textBox:<pos>`. */
    readonly key: string;
    /** The story range it belongs to (see `findStoryGroup`). */
    readonly group: string;
    /** The Find In choice that searches it. */
    readonly scope: Exclude<FindScope, 'all'>;
    readonly doc: ProseMirrorNode;
    /** A text box's position in the body, or in its header, footer or note's document. */
    readonly textBoxPos?: number;
    /** A text box inside a header, footer or note: that story's key and document. */
    readonly ownerKey?: string;
    readonly ownerDoc?: ProseMirrorNode;
    /**
     * False for a text box Word wrote in a form this editor cannot rewrite, and for a comment whose
     * source holds more than plain text; other units are always true.
     */
    readonly replaceable: boolean;
}
export interface StoryMatch extends DocumentMatch {
    readonly unit: SearchUnit;
    /** The unit's index in search order. */
    readonly order: number;
}
/** An open in-place story editor, whose live document stands in for the model's copy. */
export interface OpenStory {
    readonly key: string;
    readonly doc: ProseMirrorNode;
}
/** A text box's matches, rewritten together. */
export interface TextBoxReplacement {
    readonly unit: SearchUnit;
    readonly targets: readonly ReplacementTarget[];
}
/** The body only: Find without a story host. */
export declare function mainUnits(body: ProseMirrorNode): SearchUnit[];
/**
 * Every unit of the document in search order, or only those of the Find In choice `scope`. `open`
 * replaces its story's model copy.
 */
export declare function searchUnits(body: ProseMirrorNode, model: DocumentModel, open?: OpenStory, scope?: FindScope): SearchUnit[];
/** Every match in every unit, in search order. */
export declare function findUnitMatches(units: readonly SearchUnit[], query: string, options: FindOptions): StoryMatch[];
/** A text box's or comment's lines after the replacements; a paragraph mark starts a line. */
export declare function replacedLines(unit: SearchUnit, targets: readonly ReplacementTarget[]): string[];
/**
 * Rewrites a text box of `tr`'s document, found at its search position mapped through `tr`'s
 * earlier steps; returns false when it is gone or cannot be rewritten.
 */
export declare function rewriteTextBox(tr: Transaction, box: TextBoxReplacement): boolean;
/**
 * A header, footer or note's blocks after the replacements in its text and its text boxes (in its
 * editor's positions), and how many matches changed.
 */
export declare function replacedStoryBlocks(unit: SearchUnit, targets: readonly ReplacementTarget[], boxes: readonly TextBoxReplacement[], replaceFormat?: ReplaceFormatPatch): {
    blocks: Block[];
    count: number;
};
