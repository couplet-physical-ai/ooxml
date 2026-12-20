import { LUCIDE_ICON_NODES } from './lucide-icons.js';
export type LucideIconName = keyof typeof LUCIDE_ICON_NODES;
/**
 * A Lucide icon as an inline SVG, drawn from the trusted geometry table. The
 * viewer bindings draw the same glyphs through their own Lucide packages, so the
 * shared controls look identical to the rest of each chrome.
 */
export declare function createLucideIcon(doc: Document, name: LucideIconName): SVGSVGElement;
//# sourceMappingURL=lucide-icon.d.ts.map