import type { OfficeUiColorGrid } from '../controls.js';
import { type PaneFieldGroup } from './format-pane-fields.js';
export type PaneTarget = 'fill' | 'line';
export type PaneNumber = 'fillTransparency' | 'lineTransparency' | 'lineWeight';
/** Every colour the pane sets: the two paints, the pattern's background and the glow. */
export type PaneColor = PaneTarget | 'fillBackground' | 'glow';
export type PaneSection = PaneFieldGroup;
/** A button showing a colour that opens the shared colour grid under it. */
export interface FormatPaneColor {
    row: HTMLElement;
    button: HTMLButtonElement;
    grid: OfficeUiColorGrid;
}
export interface FormatPaneSection {
    set: HTMLFieldSetElement;
    none: HTMLInputElement;
    solid: HTMLInputElement;
    /** Everything that only applies to a visible fill or line. */
    details: HTMLElement;
}
export interface FormatPaneView {
    section: HTMLElement;
    hint: HTMLElement;
    fill: FormatPaneSection;
    line: FormatPaneSection;
    effects: HTMLFieldSetElement;
    colors: Record<PaneColor, FormatPaneColor>;
    numbers: Record<PaneNumber, HTMLInputElement>;
    dash: HTMLSelectElement;
    /** The fields of `PANE_FIELDS`, by key. */
    fields: Map<string, HTMLInputElement | HTMLSelectElement>;
}
export declare const GRADIENT_UNSUPPORTED = "A gradient fill is shown as saved, but its stops, angle and type cannot be changed yet.";
/** Visio's dash types 1-23; 0 (no line) is the No line choice. */
export declare const DASH_TYPES: {
    value: string;
    label: string;
}[];
/**
 * The Format Shape task pane view: Fill, Line and Effects, as plain controls the pane class
 * drives. Fill and Line start with their none/solid choice, colour and transparency; the rest of
 * each section comes from `PANE_FIELDS`.
 */
export declare function createFormatPaneView(doc: Document): FormatPaneView;
