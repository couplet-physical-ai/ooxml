import { type PropertyValues, type TemplateResult } from 'lit';
import type { ChartEditIntent, ChartSpace } from 'ooxml-core/chart';
import type { DrawingColorTheme } from 'ooxml-core/drawingml';
import { OfficeElement } from '../base.js';
import { type ChartFormatTranslate } from './format-pane-common.js';
import { type ChartFormatControlTags } from './format-pane-fields.js';
import type { ChartFormatFieldValue, ChartFormatPaneModel, ChartFormatText } from './format-pane-types.js';
import type { ChartFormatSource } from './format-pane-view.js';
/** What `office-chart-format-edit` carries: the field change and, where one exists, its intent. */
export interface ChartFormatEditDetail {
    /** The target key (`chartArea`, `series:0`, `axis:1`...). */
    target: string;
    /** The field id (`fill.color`, `series.gapWidth`...). */
    field: string;
    value: ChartFormatFieldValue;
    /** The neutral chart edit, or `null` for a field no neutral operation covers. */
    intent: ChartEditIntent | null;
}
export type ChartFormatEditEvent = CustomEvent<ChartFormatEditDetail>;
export type ChartFormatTargetEvent = CustomEvent<{
    target: string;
}>;
/**
 * `<office-ui-chart-format-pane>`: the chart Format task pane every product shares (Format Chart
 * Area, Format Data Series, Format Axis, ...): the element picker, Chart Options and Text Options,
 * the icon tabs and their collapsible sections. Give it a `source` (what the chart reads as, see
 * `ChartFormatSource`) or a `chartSpace` (read through `chartSpaceFormatSource`) and a `target`
 * key; it applies nothing itself. Each committed field fires `office-chart-format-edit` with the
 * field, its value and the typed `ChartEditIntent` (`applyChartEditIntent` runs it over a
 * `ChartSpace`; other products map it onto their own edits), then repaints from the source the
 * host sets back. The picker fires `office-chart-format-target`, Close and Escape
 * `office-chart-format-close`. A source with a `slots.fill` name leaves that section to the host's
 * light-DOM child with the same `slot`. Captions (`chartFormat.*` keys) come from the pane's own
 * dictionary for `locale`; `translateLabel(key, params, fallback)` overrides the ones a product
 * words differently. `disabled` makes every control read-only. It lays
 * out in flow; a product docks it.
 */
export declare class OfficeUiChartFormatPane extends OfficeElement {
    static editEvent: string;
    static targetEvent: string;
    static closeEvent: string;
    static controlTags: ChartFormatControlTags;
    static styles: import("lit").CSSResult[];
    static properties: {
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
    };
    /** Properties a host may set before the element is defined; replayed through their setters. */
    static replayed: readonly string[];
    /** Every control is read-only and nothing is emitted. */
    disabled: boolean;
    private sourceValue;
    private spaceValue;
    private themeValue;
    private picturesValue;
    private targetValue;
    private translator;
    private localeValue;
    /** The translator captions go through: the product's, then the pane's own dictionary. */
    private captions;
    private paneTab;
    private paneMode;
    private collapsed;
    /** After an edit, write the model's values even into the focused box (a refused value). */
    private forceSync;
    /** The pane title, the host's accessible name. */
    private hostLabel;
    /** The value each box and select was last given, to tell typing from a stale value. */
    private synced;
    constructor();
    connectedCallback(): void;
    /** What the pane reads; replaces `chartSpace`. */
    get source(): ChartFormatSource | undefined;
    set source(value: ChartFormatSource | undefined);
    /** A chart part model, read through `chartSpaceFormatSource` with `theme`. */
    get chartSpace(): ChartSpace | undefined;
    set chartSpace(value: ChartSpace | undefined);
    /**
     * Offer Picture or texture fill for a `chartSpace`: set by a host that keeps the chart's
     * `pictureSources` and stores pending pictures when it saves (`embedChartSpacePictures`).
     */
    get pictures(): boolean;
    set pictures(value: boolean);
    /** Resolves scheme colours of a `chartSpace`. */
    get theme(): DrawingColorTheme | undefined;
    set theme(value: DrawingColorTheme | undefined);
    /** The element the pane formats (`chartArea`, `series:0`, `axis:1`, ...). */
    get target(): string;
    set target(value: string);
    /** Translates captions: `(key, params, fallback)`, returning the key when it has none. */
    get translateLabel(): ChartFormatTranslate;
    set translateLabel(value: ChartFormatTranslate | undefined);
    /**
     * The display locale of the pane's own captions (`en`, `fr`, `de`, `es`, `zh-CN`; any BCP 47
     * tag maps onto them). `translateLabel` still wins where it knows a key.
     */
    get locale(): string;
    set locale(value: string | undefined);
    private themeOptions;
    private statics;
    protected tr: (text: ChartFormatText) => string;
    private label;
    /** The pane for the current source, target, tab and mode, or undefined without a source. */
    protected model(): ChartFormatPaneModel | undefined;
    /** A committed field: its edit (with the neutral intent) goes to {@link commit}. */
    private edit;
    /**
     * Fires the edit event. A product subclass that applies edits itself overrides this (PowerPoint
     * maps the edit onto its own chart model); either way the pane repaints afterwards.
     */
    protected commit(edit: ChartFormatEditDetail): void;
    /** Repaints every value from the model, even the box being typed in (a refused value). */
    protected refreshValues(): void;
    protected pickTarget(target: string): void;
    protected requestClose(): void;
    private toggleText;
    private onKey;
    private preview;
    private section;
    render(): TemplateResult;
    protected updated(changed: PropertyValues): void;
}
export declare const defineChartFormatPane: import("../index.js").Definer;
declare global {
    interface HTMLElementTagNameMap {
        'office-ui-chart-format-pane': OfficeUiChartFormatPane;
    }
}
