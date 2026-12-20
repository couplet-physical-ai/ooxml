import { type Node as ProseMirrorNode } from 'prosemirror-model';
import { type Block, type DocumentModel, type ReviewDisplayMode, type TextBoxContent, type ThemeCatalog } from 'ooxml-core/docx';
import { type PictureSource } from './picture-paint.js';
/** How story blocks are rendered. */
export interface StoryRenderOptions {
    /** Package pictures to URLs, through the editor's media cache; without it pictures show empty. */
    pictureUrl?: PictureSource;
    /**
     * Draft view's header, footer and note previews: floating (`wp:anchor`) drawings are left out, as
     * Word's Draft view leaves them out; inline drawings are shown.
     */
    omitFloating?: boolean;
}
/**
 * A Draft view preview of a header, footer or note: its blocks read-only, pictures through the
 * editor's media cache, and floating drawings left out as Word's Draft view leaves them out.
 */
export declare function renderStoryPreview(blocks: Block[], model: DocumentModel | undefined, mode?: ReviewDisplayMode, pictureUrl?: PictureSource): DocumentFragment;
/** Story blocks as read-only DOM, with styles resolved through `model` when it is given. */
export declare function renderBlocks(blocks: Block[], model?: DocumentModel, mode?: ReviewDisplayMode, options?: StoryRenderOptions): DocumentFragment;
/**
 * A text box's paragraphs laid over its shape: inset as its `wps:bodyPr` says, anchored to the top,
 * middle or bottom, turned for vertical text, unwrapped for `wrap="none"`, and clipped to the
 * shape's extent. `color` is the text colour where runs set none (`shapePaint`'s `textColor`: white
 * on the default and dark fills). The editing surface and Draft view's previews flow these
 * paragraphs by CSS; Print Layout draws the lines the page engine lays out (`TextBoxLayout`), with
 * autofit and linked boxes.
 */
export declare function paintWordArtEffects(element: HTMLElement, content: TextBoxContent): void;
export declare function wordArtWarpElement(content: TextBoxContent, width: number, height: number): HTMLElement | undefined;
export declare function textBoxContentElement(content: TextBoxContent, model?: DocumentModel, color?: string, pictureUrl?: PictureSource): HTMLElement;
export declare function paintShape(dom: HTMLElement, holder: HTMLElement, node: ProseMirrorNode, theme: ThemeCatalog | undefined, model: DocumentModel | undefined, selected?: boolean, pictureUrl?: PictureSource): void;
