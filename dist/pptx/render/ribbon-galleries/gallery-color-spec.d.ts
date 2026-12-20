/**
 * A compact spelling of an OOXML colour choice for gallery catalogues:
 * `'accent1 satMod:200000 tint:72000'` is `<a:schemeClr val="accent1"><a:satMod
 * val="200000"/><a:tint val="72000"/></a:schemeClr>` and `'#7D7D7D alpha:73000'`
 * is the `a:srgbClr` twin. Transforms keep their written order, which OOXML
 * applies in sequence, so a catalogue line reads exactly like the captured XML.
 *
 * @module render/ribbon-galleries/gallery-color-spec
 */
import type { PptxThemeColorRef, XmlObject } from 'ooxml-core/pptx';
/** The colour-choice node (`{ 'a:schemeClr': {...} }` / `{ 'a:srgbClr': {...} }`). */
export declare function colorSpecXml(spec: string): XmlObject;
/** The `a:alpha` of a spec as a 0-1 opacity, or undefined when opaque. */
export declare function colorSpecOpacity(spec: string): number | undefined;
/** A resolved colour spec: hex (no alpha), opacity, the XML node and a typed ref when expressible. */
export interface ResolvedColorSpec {
    hex: string;
    opacity?: number;
    xml: XmlObject;
    ref?: PptxThemeColorRef;
}
/** Resolve `spec` against the deck's `themeColorMap` exactly as the load path would. */
export declare function resolveColorSpec(spec: string, themeColorMap: Readonly<Record<string, string>> | undefined): ResolvedColorSpec;
//# sourceMappingURL=gallery-color-spec.d.ts.map