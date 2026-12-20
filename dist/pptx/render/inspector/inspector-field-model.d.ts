/**
 * The inspector's field descriptor model: one framework-neutral description of
 * a Format pane section (its optional on/off toggle and its fields), written
 * once here and drawn by ONE generic field renderer per binding.
 *
 * A descriptor is generic over the value it edits (`T`, e.g. a `ShapeStyle` or
 * a `PptxElement`) and the patch a change produces (`P`, e.g. a
 * `Partial<ShapeStyle>`), so the same model serves every section. A binding
 * never reads or writes the model itself: it asks {@link resolveInspectorSections}
 * for the current views (labels, bounds, values) and turns a control event into
 * a patch with {@link inspectorFieldPatch} / {@link inspectorTogglePatch}.
 *
 * @module render/inspector/inspector-field-model
 */
/**
 * What a field edits, which decides its control and how input is coerced:
 * - `number`, `length`: a number box, clamped to `min`/`max`.
 * - `angle`: a number box whose value wraps into `[0, 360)`.
 * - `percent`: a 0-100 slider, clamped.
 * - `color`: a colour picker; the value is a `#rrggbb` string.
 * - `select`: a drop-down of `options`.
 * - `toggle`: a checkbox.
 * - `gallery`: a grid of choices, each previewed on the field's picture with
 *   its option's CSS `previewFilter` (the artistic effects), or without a
 *   picture on its own `previewBackground` swatch (the gradient galleries).
 * - `text`: a text box (a multi-line one when the field is `multiline`); the
 *   value is the string as typed, an empty one included.
 */
export type InspectorFieldKind = 'number' | 'length' | 'angle' | 'percent' | 'color' | 'select' | 'toggle' | 'text' | 'gallery';
/** The control a binding draws for a field kind. */
export type InspectorFieldControl = 'number' | 'range' | 'color' | 'select' | 'checkbox' | 'text' | 'textarea' | 'gallery';
/** A value a field reads or a control reports. */
export type InspectorFieldValue = number | string | boolean;
/** One choice of a `select` field. */
export interface InspectorFieldOption {
    value: string;
    /** Translation key of the choice's label. */
    labelKey: string;
    /**
     * A label shown as it is, for a choice that comes from the document (a
     * slide title, a custom show name); wins over `labelKey`.
     */
    label?: string;
    /** A `gallery` choice's CSS filter, applied to the field's preview picture. */
    previewFilter?: string;
    /**
     * A `gallery` choice's own swatch, a CSS `background` (a gradient), painted
     * when the field has no preview picture.
     */
    previewBackground?: string;
    /**
     * Parameters of `labelKey`, each a translation key translated first
     * (`{ color: 'pptx.themeColor.accent1' }` for "Light Gradient - {{color}}").
     */
    labelArgs?: Readonly<Record<string, string>>;
}
/** One editable field of a section. */
export interface InspectorFieldDescriptor<T, P> {
    /** Stable id within its section; what a change names. */
    id: string;
    kind: InspectorFieldKind;
    /** Translation key of the field's caption (also its accessible name). */
    labelKey: string;
    min?: number;
    max?: number;
    step?: number;
    /** Unit suffix a binding may show ("pt", "%", "°"). */
    unit?: string;
    /** Decimal places a numeric value is shown with (default 2, as PowerPoint's panes). */
    decimals?: number;
    /** Spans the full width of a two-column field grid. */
    wide?: boolean;
    /** `data-testid` of the control. */
    testId?: string;
    options?: readonly InspectorFieldOption[];
    /**
     * The choices resolved at render time from the value the descriptors read
     * (the deck's slides, its custom shows); wins over `options`.
     */
    optionsOf?: (target: T) => readonly InspectorFieldOption[];
    /** The upper bound resolved at render time (a clip's live duration); wins over `max`. */
    maxOf?: (target: T) => number | undefined;
    /** A `gallery` field's preview picture (a URL), resolved from the target. */
    previewImageOf?: (target: T) => string | undefined;
    /** A `text` field takes several lines (a text area). */
    multiline?: boolean;
    /** Translation key of a `text` field's placeholder. */
    placeholderKey?: string;
    /** Hide the field for this value (the field is shown when absent). */
    visibleWhen?: (target: T) => boolean;
    /** The field's current value. */
    read: (target: T) => InspectorFieldValue;
    /** The patch that sets the field to an already coerced `value`. */
    write: (target: T, value: InspectorFieldValue) => P;
}
/** A section's on/off switch (Shadow, Glow, ...); its fields show only when on. */
export interface InspectorSectionToggle<T, P> {
    isOn: (target: T) => boolean;
    enable: (target: T) => P;
    disable: (target: T) => P;
    /** `data-testid` of the checkbox. */
    testId?: string;
}
/** A titled group of fields, optionally behind a toggle. */
export interface InspectorSectionDescriptor<T, P> {
    id: string;
    /**
     * Translation key of the section title (the toggle's caption when
     * toggleable). A section without a toggle may omit it to draw its fields
     * untitled inside a pane that already heads them.
     */
    labelKey?: string;
    /** Direct section title when it comes from the document. */
    label?: string;
    toggle?: InspectorSectionToggle<T, P>;
    fields: readonly InspectorFieldDescriptor<T, P>[];
}
/** What a binding draws for one field. */
export interface InspectorFieldView {
    id: string;
    kind: InspectorFieldKind;
    control: InspectorFieldControl;
    labelKey: string;
    value: InspectorFieldValue;
    min?: number;
    max?: number;
    step?: number;
    unit?: string;
    wide: boolean;
    testId?: string;
    options?: readonly InspectorFieldOption[];
    /** Translation key of a text control's placeholder. */
    placeholderKey?: string;
    /** A gallery's preview picture. */
    previewImage?: string;
}
/** What a binding draws for one section. */
export interface InspectorSectionView {
    id: string;
    /** Absent for an untitled section (never for a toggleable one). */
    labelKey?: string;
    label?: string;
    /** The section has an on/off checkbox. */
    toggleable: boolean;
    /** The toggle is on (always `true` for a section without one). */
    on: boolean;
    toggleTestId?: string;
    /** The visible fields; empty while a toggle is off. */
    fields: InspectorFieldView[];
}
/** Resolve the sections' current views for `target`. */
export declare function resolveInspectorSections<T, P>(sections: readonly InspectorSectionDescriptor<T, P>[], target: T): InspectorSectionView[];
/**
 * Coerce a raw control value (an input's string, a checkbox's boolean) for
 * `field`: numbers are parsed and clamped (angles wrap), toggles become
 * booleans, colours and choices stay strings. `undefined` when the input is
 * not a usable value (an empty or non-numeric box), so nothing is written.
 */
export declare function coerceInspectorFieldValue<T, P>(field: InspectorFieldDescriptor<T, P>, raw: InspectorFieldValue, target?: T): InspectorFieldValue | undefined;
/**
 * The patch for a control change: `raw` is the control's value. `undefined`
 * when the section or field is unknown or the input is unusable.
 */
export declare function inspectorFieldPatch<T, P>(sections: readonly InspectorSectionDescriptor<T, P>[], sectionId: string, fieldId: string, target: T, raw: InspectorFieldValue): P | undefined;
/** The patch for switching a section's toggle; `undefined` without one. */
export declare function inspectorTogglePatch<T, P>(sections: readonly InspectorSectionDescriptor<T, P>[], sectionId: string, target: T, on: boolean): P | undefined;
//# sourceMappingURL=inspector-field-model.d.ts.map