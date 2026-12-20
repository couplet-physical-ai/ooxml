import type { DocxDiagram, ThemeCatalog } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { NodeView } from 'prosemirror-view';
import type { EditorLocale } from './localization.js';
/**
 * Registers `<office-ui-smartart>` once, loading the SmartArt UI and the element's renderer on
 * first use; a no-op without a DOM (server rendering). Elements made before it resolves upgrade.
 */
export declare const registerSmartArt: () => Promise<void>;
/** The accessible name: alt text, then title, then the object name, then a generic label. */
export declare function diagramLabel(node: ProseMirrorNode, diagram: DocxDiagram): string;
/** A labelled box listing the node text, for a diagram with no drawing to show. */
export declare function smartArtPlaceholder(diagram: DocxDiagram): HTMLElement;
/**
 * Node view for an image node that carries a SmartArt `diagram`: mounts `<office-ui-smartart>`
 * with the cached drawing (theme colours resolved), scaled from the diagram frame to the run's
 * size. A diagram without a cached drawing (inserted or edited here, or saved without one) is
 * drawn with the core's approximate layout instead. The node stays an atom: SmartArt Design and
 * the text pane edit it, and a changed node is rebuilt.
 */
export declare function smartArtNodeView(node: ProseMirrorNode, diagram: DocxDiagram, theme: ThemeCatalog | undefined, locale?: EditorLocale, pictureResolver?: (partName: string) => string | undefined): NodeView;
