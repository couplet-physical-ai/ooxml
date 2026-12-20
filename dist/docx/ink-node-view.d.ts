import type { DocxInk } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
/** The ink of an image node, when it is ink. */
export declare const inkOf: (node: ProseMirrorNode) => DocxInk | undefined;
/** Paints ink into `dom`: its SVG, size and floating position (a selected drawing stays selected). */
export declare function paintInk(dom: HTMLElement, node: ProseMirrorNode): void;
