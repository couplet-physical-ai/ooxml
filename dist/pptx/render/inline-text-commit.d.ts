import type { PptxElement } from 'ooxml-core/pptx';
import type { InlineTextEditSnapshot } from './inline-list-types.js';
/**
 * Reconcile a committed plain-text edit with an element's existing rich runs.
 *
 * Editor surfaces expose plain text, but the model still owns per-run styles,
 * bullets, fields and paragraph properties. An unchanged blur is not an edit;
 * a changed value is remapped onto the authored segments instead of flattening
 * them.
 */
export declare function buildInlineTextCommitPatch(element: PptxElement | undefined, text: string, snapshot?: InlineTextEditSnapshot): Partial<PptxElement> | undefined;
//# sourceMappingURL=inline-text-commit.d.ts.map