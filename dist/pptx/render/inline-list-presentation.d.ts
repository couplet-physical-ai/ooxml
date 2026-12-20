import type { TextSegment } from 'ooxml-core/pptx';
import type { RenderParagraph } from './paragraph-types.js';
/** Presentation only. Native children, their identities and Undo remain untouched. */
export declare function inlineListPresentationCss(document: Document, scope: string, paragraphs: RenderParagraph[], segments: TextSegment[], fontScale?: number): string;
//# sourceMappingURL=inline-list-presentation.d.ts.map