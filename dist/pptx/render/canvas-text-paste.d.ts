import type { TextPptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types.js';
/** A canvas paste starts a new paragraph body. Preserve the first paragraph's
 * list and indentation too, since there is no existing paragraph to join. */
export declare function clipboardTextBox(html: string, plain: string, size: CanvasSize, textOnly: boolean): TextPptxElement | undefined;
//# sourceMappingURL=canvas-text-paste.d.ts.map