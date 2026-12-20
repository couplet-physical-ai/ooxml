import type { ResolvedCustomization } from './customization-resolve.js';
import type { RibbonControlId, RibbonGroupId } from './ribbon-control-ids.js';
/** Attribute naming a ribbon group on its wrapper element. */
export declare const RIBBON_GROUP_ATTR = "data-ribbon-group";
/** Attribute naming a ribbon control on its element. */
export declare const RIBBON_CONTROL_ATTR = "data-ribbon-control";
/**
 * Attribute a binding puts on its viewer root so the generated rules only
 * reach its own ribbon when two viewers share a page. The value is any
 * per-instance token.
 */
export declare const RIBBON_SCOPE_ATTR = "data-pptx-ribbon-scope";
/** True when `id` names a catalogued ribbon group. */
export declare function isRibbonGroupId(id: string): id is RibbonGroupId;
/** True when `id` names a catalogued ribbon control. */
export declare function isRibbonControlId(id: string): id is RibbonControlId;
/** True unless the host hid this group. */
export declare function isRibbonGroupVisible(resolved: ResolvedCustomization, id: RibbonGroupId): boolean;
/**
 * Deprecated ids that stand for several controls. `insert.text.field` was the Header, Date and
 * Slide Number menu; hiding it still hides the two buttons that replaced it.
 */
export declare const RIBBON_CONTROL_ALIASES: Readonly<Record<string, readonly RibbonControlId[]>>;
/** True unless the host hid this control, an alias that covers it, or the group it sits in. */
export declare function isRibbonControlVisible(resolved: ResolvedCustomization, id: RibbonControlId): boolean;
/** The attribute map a binding spreads onto a group wrapper. */
export declare function ribbonGroupAttrs(id: RibbonGroupId): Record<typeof RIBBON_GROUP_ATTR, string>;
/** The attribute map a binding spreads onto a control. */
export declare function ribbonControlAttrs(id: RibbonControlId): Record<typeof RIBBON_CONTROL_ATTR, string>;
/**
 * The stylesheet that removes every group and control the host hid, or `''`
 * when nothing is hidden. Pass the viewer's scope token (the value of its
 * {@link RIBBON_SCOPE_ATTR}) to confine the rules to that viewer; omit it for
 * a document-wide sheet. Ids are validated against the catalogue, so a stray
 * string from a host cannot inject CSS.
 */
export declare function ribbonCustomizationCss(resolved: ResolvedCustomization, scope?: string): string;
//# sourceMappingURL=ribbon-control-visibility.d.ts.map