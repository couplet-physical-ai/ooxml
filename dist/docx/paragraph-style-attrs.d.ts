import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Decoration } from 'prosemirror-view';
import { type DocumentModel, type ParagraphFormatting, type ParagraphListLabel } from 'ooxml-core/docx';
import { type ParagraphBoxGroupView } from 'ooxml-core/docx/ui';
import type { scaleMeasurer } from './run-scale.js';
import type { ReviewDisplayMode } from './review-display.js';
import { type displayParagraph } from './review-paragraph-display.js';
/** The attributes of a paragraph's node decoration. */
export type ParagraphAttrs = Parameters<typeof Decoration.node>[2];
/** What one pass knows about a paragraph. Entries belong to one pass and change with it. */
export interface Entry {
    node: ProseMirrorNode;
    pos: number;
    readonly tableParagraph: ParagraphFormatting | undefined;
    readonly effective: ParagraphFormatting;
    readonly styleId: string | undefined;
    label: ParagraphListLabel | undefined;
    rendered: ParagraphAttrs | undefined;
}
export interface PassInputs {
    readonly model: DocumentModel;
    readonly mode: ReviewDisplayMode;
    /** Ids of the paragraphs that end a section, the body's last section excepted. */
    readonly sectionBreaks: ReadonlySet<string | undefined>;
    readonly measurer: ReturnType<typeof scaleMeasurer>;
    readonly pictureUrl: ((partName: string, contentType: string) => string | undefined) | undefined;
}
/**
 * A paragraph's display reads the entries from one before to two after it (`render`: its
 * contextual spacing the adjacent ones, its border group the keys beside it and the next one's
 * spacing), so a change to one entry reaches two before it and one after.
 */
export declare const REACH_BEFORE = 2;
export declare const REACH_AFTER = 1;
/** The first entry at or after `pos`. */
export declare function firstFrom(entries: readonly Entry[], pos: number): number;
/**
 * The spacing and border box of entries `from` to `to` that their neighbours decide: contextual
 * spacing compares a paragraph with its adjacent siblings, and a border group's box with the
 * paragraphs on both sides and the spacing of the next.
 */
export declare function neighbourDisplay(entries: readonly Entry[], from: number, to: number): {
    contextual: {
        beforeTwips?: number;
        afterTwips?: number;
    };
    group: ParagraphBoxGroupView | undefined;
}[];
export interface ParagraphDisplay {
    readonly effective: ParagraphFormatting;
    readonly label: ParagraphListLabel | undefined;
    /** Spacing after contextual spacing and border groups. */
    readonly contextual: {
        beforeTwips?: number | undefined;
        afterTwips?: number | undefined;
    };
    readonly box: ParagraphBoxGroupView['box'] | undefined;
    readonly model: DocumentModel;
    readonly mode: ReviewDisplayMode;
    readonly measurer: ReturnType<typeof scaleMeasurer>;
    readonly pictureUrl: ((partName: string, contentType: string) => string | undefined) | undefined;
}
/** How the editor draws a paragraph: its formatting as CSS, its list marker and direction. */
export declare function paragraphDecorationAttrs(node: ProseMirrorNode, projected: ReturnType<typeof displayParagraph>, display: ParagraphDisplay): ParagraphAttrs;
