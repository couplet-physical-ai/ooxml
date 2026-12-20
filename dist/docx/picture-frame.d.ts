import { type DrawingFill } from 'ooxml-core/drawingml';
import { type InlineImage } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
/**
 * The frame `markup` (whose ids start with `idPrefix`) as an `<svg>` in `doc`, with its ids made
 * unique and its picture paint defined from `fill` and `url`; undefined when it does not parse.
 */
export declare function pictureFrameElement(doc: Document, markup: string, idPrefix: string, fill: Extract<DrawingFill, {
    kind: 'picture';
}> | undefined, url: string, width: number, height: number, picture3d?: InlineImage['picture3d']): SVGSVGElement | undefined;
/**
 * Places a picture's frame on the editing surface: in line (with the room Word keeps for its
 * border and effects), or where its anchor puts it (`pictureFloatStyle`), in front of or behind
 * the text. A floating shape or text box is placed the same way, with its own `base` classes.
 */
export declare function placePicture(dom: HTMLElement, node: ProseMirrorNode, base?: readonly string[]): void;
/**
 * Points the pictures of a group or drawing canvas painted by the core (`href="docx-part:..."`) at
 * their bytes through `url`; a picture without bytes loses its `href` and draws nothing.
 */
export declare function resolvePictureParts(svg: Element, url: ((partName: string, contentType: string) => string | undefined) | undefined): void;
