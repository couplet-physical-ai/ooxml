import type { DocxDiagram, ThemeCatalog } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type EditorLocale } from './localization.js';
/** What the shared renderer reports (`office-smartart-render`), as far as this view reads it. */
interface RenderReport {
    approximatedGeometries?: string[];
    approximatedFills?: string[];
    flattened3d?: number;
    approximated3d?: number;
}
/**
 * Registers `<office-ui-smartart>` once, loading its renderer on first use; a no-op without a DOM
 * (server rendering). Elements made before it resolves upgrade then.
 */
export declare function registerSmartArt(): Promise<void>;
/** Honest, human-readable notes shown beside the diagram (never a fidelity claim). */
export declare function diagramNotes(diagram: DocxDiagram, report: RenderReport | undefined, themed?: {
    unappliedTransforms: string[];
    alphaDropped: boolean;
}, approximate?: string, locale?: EditorLocale): string[];
/** The node view's frame and the parts of it this module fills. */
export interface SmartArtViewParts {
    dom: HTMLElement;
    /** The "i" button; the drawing goes before it. */
    info: HTMLElement;
    /** The notes the button shows. */
    panel: HTMLElement;
    node: ProseMirrorNode;
    diagram: DocxDiagram;
    theme: ThemeCatalog | undefined;
    locale: EditorLocale;
    pictureResolver: ((partName: string) => string | undefined) | undefined;
}
/**
 * Draws the diagram into the node view's frame: the cached drawing scaled from the diagram frame to
 * the run's size, else the approximate layout, else a labelled box listing the node text.
 */
export declare function renderSmartArtView(parts: SmartArtViewParts): void;
export {};
