import { nothing } from 'lit';
import type { MediaPptxElement } from 'ooxml-core/pptx';
import type { ContextualControls, ContextualFields } from './contextual-ribbon-fields.js';
/** The live canvas node. The slide rail can contain another copy of the same id. */
export declare function ribbonMediaNode(host: HTMLElement, id: string): HTMLMediaElement | undefined;
export declare function renderMediaControls(ctx: ContextualControls, fields: ContextualFields, media: MediaPptxElement): typeof nothing | import("lit").TemplateResult<1>;
//# sourceMappingURL=contextual-media-ribbon.d.ts.map