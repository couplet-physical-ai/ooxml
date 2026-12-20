import { type VisioTemplateId } from 'ooxml-core/visio/ui';
/**
 * The first page of a New template drawn by the viewer's own page renderer: the template is built
 * as a real drawing, parsed and exported as a static SVG, returned as an image data URL. Nothing
 * is hand drawn, so a tile always matches what the template creates. Undefined when it cannot be
 * rendered (no DOM, or a failure), in which case the tile keeps its text only.
 */
export declare function templateThumbnail(id: VisioTemplateId): Promise<string | undefined>;
/** Fill the thumbnail of every New tile under `root`, once; later calls reuse the cached images. */
export declare function fillTemplateThumbnails(root: ParentNode): Promise<void>;
