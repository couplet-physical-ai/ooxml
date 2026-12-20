import { type VisioShape, type VisioShapeFormatEdit } from 'ooxml-core/visio';
import { visioShapeEffectValues, visioShapeFormattingState } from 'ooxml-core/visio/ui';
export type PanePatch = Omit<VisioShapeFormatEdit, 'type' | 'pageId' | 'shapeId'>;
/** Where a field sits: under the fill choices, under the line choices, or in Effects. */
export type PaneFieldGroup = 'fill' | 'line' | 'effects';
/** What a field reads its value from: the selection and its common formatting. */
export interface PaneFieldContext {
    shapes: readonly VisioShape[];
    common: ReturnType<typeof visioShapeFormattingState>;
    effects: readonly ReturnType<typeof visioShapeEffectValues>[];
}
export interface PaneField {
    /** Connector settings are unavailable for a mixed or 2D selection. */
    connectorOnly?: boolean;
    key: string;
    label: string;
    group: PaneFieldGroup;
    /** A list of choices; without it the field is a number. */
    options?: readonly {
        value: string;
        label: string;
    }[];
    /** Largest number accepted, and what the reason calls the value. */
    max?: number;
    step?: string;
    name?: string;
    /** The selection's value as field text; empty when the shapes differ. */
    read(context: PaneFieldContext): string;
    patch(value: number, context: PaneFieldContext): PanePatch;
}
/**
 * The Format Shape pane's fields beyond colour, transparency, width and dash: Visio's fill
 * pattern, line cap, line ends and rounding, and the Effects section. Each is one existing
 * `format-shape` property, read from the selection and applied at once.
 */
export declare const PANE_FIELDS: readonly PaneField[];
export declare function paneFieldContext(shapes: readonly VisioShape[]): PaneFieldContext;
/** The glow colour is a colour control of its own; the patch keeps the glow's other values. */
export declare const glowColorPatch: (shapes: readonly VisioShape[], color: string) => PanePatch;
/** One labelled row with a select or number input carrying `data-pane-field`. */
export declare function paneFieldRow(doc: Document, field: PaneField): {
    row: HTMLLabelElement;
    input: HTMLInputElement | HTMLSelectElement;
};
