import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import type { ElementBulletPatch } from './bullet-toggle.js';
import type { InlineTextSelection } from './inline-selection-utils.js';
import type { ListStyleUpdateOptions } from './text-list-style-update.js';
/** Format the current rich draft. The caller must reconcile its live DOM before committing. */
export declare function buildInlineListStylePatch(element: PptxElement, updates: Partial<TextStyle>, selection: InlineTextSelection | null, options?: ListStyleUpdateOptions): ElementBulletPatch | undefined;
//# sourceMappingURL=inline-list-style.d.ts.map