import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Decoration } from 'prosemirror-view';
/** Atomic scaled spans must not create a line break at a formatting boundary.
 * Keep the paragraph's source whitespace and expose only the core's text breaks.
 * Empty wbr widgets have no text to leak into copying, editing or serialization.
 */
export declare function scaledParagraphBreaks(paragraph: ProseMirrorNode, start: number): Decoration[];
