/**
 * Templates for the fields of the chart Format pane, drawn from their
 * descriptors (moved from PowerPoint's imperative
 * `web-components/chart-format-pane-fields.ts`). Choice controls use the tags
 * the element names, so a product subclass keeps its own (`pptx-ui-radio`...).
 * Values of boxes and selects are written by the element after each render
 * (`data-value`), skipping the control being typed in.
 *
 * @module chart/format-pane-fields
 */
import { type TemplateResult } from 'lit';
import type { ChartFormatField, ChartFormatFieldValue, ChartFormatText } from './format-pane-types.js';
export interface ChartFormatControlTags {
    select: string;
    radio: string;
    checkbox: string;
}
export interface FieldContext {
    tags: ChartFormatControlTags;
    tr(text: ChartFormatText): string;
    change(id: string, value: ChartFormatFieldValue): void;
    /** Shows `value` in the box of field `id` without committing it. */
    preview(id: string, value: number, text: string): void;
    locked: boolean;
    autoLabel: string;
}
/** The template of one field. */
export declare function fieldTemplate(field: ChartFormatField, ctx: FieldContext): TemplateResult;
