import type { MediaPptxElement } from 'ooxml-core/pptx';
import type { ContextualControls, ContextualFields } from './contextual-ribbon-fields.js';
type MediaCommand = 'trim' | 'remove' | 'poster' | 'current' | 'reset' | 'crop';
export declare function runMediaRibbonCommand(kind: MediaCommand, ctx: ContextualControls, fields: ContextualFields, media: MediaPptxElement, signal: AbortSignal): void;
export {};
//# sourceMappingURL=contextual-media-dialogs.d.ts.map