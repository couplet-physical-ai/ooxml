/**
 * ole-renderer-helpers.ts - framework-agnostic OLE type-resolution helpers.
 *
 * Resolves an embedded `OlePptxElement` to a narrowed application type and
 * derives the per-type brand colour, human-readable label, accessible label,
 * short badge text, display name, and placeholder box style. Shared by every
 * binding's OLE renderer (React/Vue/Angular) so the branding stays identical.
 *
 * Pure: no framework or DOM dependencies. The JSX/template that paints icons and
 * badges stays in each binding; only the type -> colour/label mapping lives here.
 *
 * @module shared/render/ole-renderer-helpers
 */
import type { OlePptxElement } from 'ooxml-core/pptx';
/**
 * Resolved OLE application type, narrowed from the raw `OleObjectType` union.
 *
 * `package` and `unknown` from the core type both collapse to `'unknown'` here
 * so that every branch is guaranteed to have a colour and label.
 */
export type ResolvedOleType = 'excel' | 'word' | 'powerpoint' | 'pdf' | 'visio' | 'mathtype' | 'unknown';
/**
 * Resolve the OLE application type from `oleObjectType`, falling back to a
 * case-insensitive substring match on `oleProgId`.
 */
export declare function resolveOleType(el: OlePptxElement): ResolvedOleType;
/** Return the brand hex colour for a resolved OLE type. */
export declare function getOleTypeColor(type: ResolvedOleType): string;
/** Return the human-readable label for a resolved OLE type. */
export declare function getOleTypeLabel(type: ResolvedOleType): string;
/**
 * Build the accessible label for an OLE element.
 *
 * - With a resolvable name (see {@link resolveOleBestName}): `"<TypeLabel>: <name>"`
 *   (e.g. `"Excel Spreadsheet: budget.xlsx"`, or `"Excel Spreadsheet: Q3 Budget"`
 *   once the object has been given a custom name via the inspector).
 * - Otherwise: just the type label (e.g. `"Embedded Object"`).
 */
export declare function getOleAriaLabel(el: OlePptxElement): string;
/**
 * Short uppercase badge text shown over the preview image.
 *
 * Returns `'OLE'` for the unknown type, otherwise the type in upper-case
 * (e.g. `'EXCEL'`, `'PDF'`).
 */
export declare function getOleBadgeLabel(type: ResolvedOleType): string;
/**
 * The primary display name shown in the placeholder box, tooltip, and other
 * captions.
 *
 * Prefers the best resolvable name (see {@link resolveOleBestName}: the
 * author's own OLE object name first, then the recovered embedded file name,
 * then the authored file name); falls back to the resolved type label when
 * none are known.
 */
export declare function getOleDisplayName(el: OlePptxElement): string;
/**
 * Build the patch to apply when the user edits an OLE object's Name field in
 * the inspector (the browser-realistic analogue of PowerPoint's own OLE
 * object rename: `p:oleObj/@name`, which already parses, saves, and syncs via
 * collaboration; only an editing surface for it was missing).
 *
 * Blank/whitespace-only input clears the name (`undefined`), so the display
 * falls back to the embedded/authored file name or type label, matching how
 * clearing PowerPoint's own object-name field behaves.
 */
export declare function buildOleObjectNamePatch(rawInput: string): {
    oleName: string | undefined;
};
/**
 * Compute the border + background style for the type-specific placeholder box.
 *
 * Uses the brand colour at 20% opacity for the border and 5% for the fill
 * (the `${color}33` / `${color}0d` hex-alpha trick). Returns a neutral CSS
 * property record; each binding casts it to its framework's style type.
 */
export declare function getPlaceholderStyle(type: ResolvedOleType): Record<string, string | number>;
//# sourceMappingURL=ole-renderer-helpers.d.ts.map