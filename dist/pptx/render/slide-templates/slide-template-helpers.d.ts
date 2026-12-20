/**
 * slide-template-helpers.ts: element factory helpers for slide templates.
 *
 * Templates are authored in EMU on the standard 16:9 reference canvas
 * (12192000 x 6858000 EMU) and converted to the deck's pixel space here.
 * Every colour is a theme-scheme reference: the resolved hex comes from the
 * deck's scheme map, and a matching `a:schemeClr` node is stashed on the
 * element (`fillColorXml` / `colorXml`) so a save round-trip re-emits the
 * theme reference instead of a hardcoded RGB.
 */
import type { PptxElement, PptxThemeColorScheme, TextStyle, XmlObject } from 'ooxml-core/pptx';
import type { EmuFrame, SlideTemplateBuildContext, SlideTemplateBuildOptions } from './slide-template-types.js';
/** Reference slide width in EMU (standard 16:9 deck). */
export declare const TEMPLATE_REF_WIDTH_EMU = 12192000;
/** Reference slide height in EMU (standard 16:9 deck). */
export declare const TEMPLATE_REF_HEIGHT_EMU = 6858000;
/** Standard content margin (0.5 inch) in EMU. */
export declare const TEMPLATE_MARGIN_EMU = 457200;
/** Content width between the standard left/right margins. */
export declare const TEMPLATE_CONTENT_WIDTH_EMU: number;
/** Resolve a scheme colour key to hex, falling back to the Office defaults. */
export declare function resolveSchemeColor(scheme: Record<string, string>, key: string): string;
/**
 * Derive the template scheme map from a deck's parsed theme colour scheme,
 * adding the standard text/background aliases (`tx1` = `dk1`, `bg1` = `lt1`,
 * `tx2` = `dk2`, `bg2` = `lt2`) templates reference. Missing slots fall back
 * to the Office defaults at resolution time.
 */
export declare function templateSchemeFromTheme(colorScheme?: Partial<PptxThemeColorScheme> | Partial<Record<string, string>>): Record<string, string>;
/** Build the `a:schemeClr` colour-choice node stashed for round-trip saves. */
export declare function schemeColorXml(key: string): XmlObject;
/** Create the build context from public options. */
export declare function createTemplateContext(options?: SlideTemplateBuildOptions): SlideTemplateBuildContext;
/** Convert an EMU reference frame into target-canvas px geometry. */
export declare function frameToPx(ctx: SlideTemplateBuildContext, frame: EmuFrame): {
    x: number;
    y: number;
    width: number;
    height: number;
};
/** Styling knobs for {@link templateText}. */
export interface TemplateTextOptions {
    name: string;
    fontSize: number;
    colorKey: string;
    bold?: boolean;
    italic?: boolean;
    align?: TextStyle['align'];
    vAlign?: TextStyle['vAlign'];
    lineSpacing?: number;
    fontFamily?: string;
}
/** Create a theme-aware text box element. */
export declare function templateText(ctx: SlideTemplateBuildContext, frame: EmuFrame, text: string, opts: TemplateTextOptions): PptxElement;
/** Styling knobs for {@link templateShape}. */
export interface TemplateShapeOptions {
    name: string;
    fillKey: string;
    shapeType?: string;
    text?: string;
    textOptions?: Omit<TemplateTextOptions, 'name'>;
    strokeKey?: string;
    strokeWidth?: number;
}
/** Create a theme-aware filled shape (optionally carrying centred text). */
export declare function templateShape(ctx: SlideTemplateBuildContext, frame: EmuFrame, opts: TemplateShapeOptions): PptxElement;
//# sourceMappingURL=slide-template-helpers.d.ts.map