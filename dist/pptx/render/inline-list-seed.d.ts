import type { PptxElement, TextSegment, TextStyle } from 'ooxml-core/pptx';
import type { InlineListParagraphFormat, InlineListSeed, InlineListSession } from './inline-list-types.js';
/** Seed descriptors once; native edits own the mounted DOM for the entire session. */
export declare function createInlineListSeed(element: PptxElement, options?: {
    includePlain?: boolean;
}): InlineListSeed | undefined;
/** Internal accessor, intentionally omitted from package exports. */
export declare function inlineListSession(seed: InlineListSeed): InlineListSession | undefined;
export declare function bindInlineListParagraph(seed: InlineListSeed, node: Node, sourceIndex: number): boolean;
export declare function bindInlineListRun(seed: InlineListSeed, node: Node, segmentIndex: number): boolean;
export declare function inlineListDescendants(node: Node): Node[];
/** Register explicit command output; applying the returned token is the adapter's edit. */
export declare function registerInlineListParagraphFormat(seed: InlineListSeed, format: InlineListParagraphFormat): string | undefined;
/** Character formatting tokens never grant field or paragraph source identity. */
export declare function registerInlineListRunStyle(seed: InlineListSeed, style: TextStyle, renderedCss?: string): string | undefined;
export declare function inlineListParagraphMetadata(source: TextSegment): Partial<TextSegment>;
//# sourceMappingURL=inline-list-seed.d.ts.map