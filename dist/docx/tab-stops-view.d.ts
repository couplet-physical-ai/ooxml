import type { DocumentModel } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Plugin } from 'prosemirror-state';
import { DecorationSet } from 'prosemirror-view';
/**
 * Whether `node` holds a tab character. An edit shares the nodes it left alone with the previous
 * document, so after one the measuring walk reads the text of the changed nodes only.
 */
export declare function hasTab(node: ProseMirrorNode): boolean;
/**
 * Sizes tabs on the editing surface at Word's tab stops (custom left/right/center/decimal stops
 * with leaders, then default half-inch stops) by measuring the rendered text, since CSS tab sizes
 * cannot follow per-paragraph stops. Display only: nothing enters the document or its history.
 */
export declare function tabStopsPlugin(model?: () => DocumentModel): Plugin<DecorationSet>;
