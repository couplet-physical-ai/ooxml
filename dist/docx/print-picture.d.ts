import type { DrawingFill, DrawingSvgShadow } from 'ooxml-core/drawingml';
import type { DocumentModel, TextBoxContent } from 'ooxml-core/docx';
import type { TextBoxLayout } from 'ooxml-core/docx/layout';
/** Draws a text box's laid-out lines over its shape, in the colour its runs take where they set none. */
export type TextBoxLayer = (layout: TextBoxLayout, color: string | undefined) => HTMLElement;
/** Resolves a package picture part to a displayable URL; undefined draws a placeholder box. */
export type PictureUrl = (partName: string, contentType: string) => string | undefined;
/**
 * Strips the active content from a chart SVG before it is imported into the
 * page: `<script>` and `<foreignObject>` elements, every `on*` event-handler
 * attribute, and `href` / `xlink:href` values other than fragments or
 * `data:image` URLs. Mirrors the rules of `src/core/docx/ui/chart-spec.ts`.
 */
export declare function sanitizeChartSvg(svg: Element): void;
export declare function pictureElement(object: {
    altText?: string;
    transform?: import('ooxml-core/docx').DrawingTransform;
    pictureFill?: Extract<DrawingFill, {
        kind: 'picture';
    }>;
    shadow?: DrawingSvgShadow;
    /** The picture's frame (border, outline shape, effects) from the layout. */
    frameSvg?: string;
    picture3d?: import('ooxml-core/docx').InlineImage['picture3d'];
    partName: string;
    contentType: string;
    widthPx: number;
    heightPx: number;
    chart?: {
        svg?: string;
        label: string;
        shape?: true;
        textColor?: string;
        rotation?: number | undefined;
        ink?: true;
    };
    textBox?: TextBoxContent;
    textBoxLayout?: TextBoxLayout;
    inlineText?: TextBoxLayout;
    groupTextBoxes?: {
        xPx: number;
        yPx: number;
        widthPx: number;
        heightPx: number;
        textBox: TextBoxContent;
        layout: TextBoxLayout;
        textColor: string;
        rotation?: number;
    }[];
    noteSeparator?: 'separator' | 'continuationSeparator';
    rule?: {
        heightPx: number;
        color: string;
        fraction: number;
        shaded: boolean;
    };
}, pictureUrl: PictureUrl | undefined, 
/** The document, whose styles a text box's paragraphs are drawn with. */
model?: DocumentModel, 
/** Draws `textBoxLayout`; without it, or without a layout, the paragraphs are flowed by CSS. */
textBoxLayer?: TextBoxLayer): HTMLElement;
