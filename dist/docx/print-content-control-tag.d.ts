/**
 * Draws a content control tag in Print Layout as the outline Word prints: an inline SVG in
 * points (its view box) holding the arc-sided path, the paragraph, row or cell marker and the
 * title on Word's baseline. The span keeps its laid-out box; the title stays its text.
 */
import { type LayoutFragment } from 'ooxml-core/docx/layout';
/** Replaces `span`'s text with the outline and title of `fragment`'s tag. */
export declare function paintPrintContentControlTag(span: HTMLElement, fragment: LayoutFragment): void;
