import { type DocumentModel, type Paragraph, type TabStop } from 'ooxml-core/docx';
/**
 * The tab stops a paragraph shows and lays out with: the stops of its style chain and the document
 * defaults, merged with its own `w:tabs` by the core's `mergeTabStops` (a direct `clear` stop
 * removes an inherited one, so none are left in the result). The paragraph's own stops stay the
 * only ones an edit writes.
 */
export declare function resolvedTabStops(paragraph: Pick<Paragraph, 'style' | 'tabStops'>, model: DocumentModel | undefined): TabStop[];
/** The same for a paragraph node's attributes. */
export declare function resolvedNodeTabStops(attrs: Record<string, unknown>, model: DocumentModel | undefined): TabStop[];
