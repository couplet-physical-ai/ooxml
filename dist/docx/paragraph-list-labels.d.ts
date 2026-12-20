import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type Paragraph, type ParagraphListLabel } from 'ooxml-core/docx';
import type { PassInputs } from './paragraph-style-attrs.js';
/**
 * The list labels of every paragraph of `doc`, counted as Word does in document order. A section
 * break's paragraph is counted with its runs (an empty one is skipped); `onSectionBreak` hears of
 * each, since its label then depends on its content.
 */
export declare function documentListLabels(doc: ProseMirrorNode, inputs: Pick<PassInputs, 'model' | 'sectionBreaks'>, project: (node: ProseMirrorNode) => Paragraph, onSectionBreak: (node: ProseMirrorNode) => void): Map<string, ParagraphListLabel>;
/**
 * Whether adding or removing `node` can change a list label: it is numbered (directly or by its
 * style), shares an id with a labelled paragraph (labels are kept by id), shows a fixed label, or
 * ends a section. Any other paragraph leaves every list counter where it was.
 */
export declare function movesListCounter(node: ProseMirrorNode, paragraph: Paragraph, labels: ReadonlyMap<string, ParagraphListLabel>, inputs: Pick<PassInputs, 'model' | 'sectionBreaks'>): boolean;
