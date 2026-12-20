import type { Translator } from '../i18n/translator.js';
import type { PptxElement, PptxSection, PptxSlide } from 'ooxml-core/pptx';
import type { SummaryZoomMutation } from 'ooxml-core/pptx/editor/render/summary-zoom-operations';
import type { CanvasSize } from '../types.js';
import type { TextBoxBounds } from './editor-insert.js';
export type RibbonInsertCommand = 'textBox' | 'table' | 'image' | 'media' | 'smartArt' | 'equation' | 'link' | 'headerFooter' | 'comment';
/** A slide layout the New Slide gallery offers (the host's `layoutOptions`). */
export interface InsertSlideLayout {
    path: string;
    name: string;
}
/**
 * The layout a New Slide request means: the chosen one, else the active slide's layout, else
 * the first the deck offers (PowerPoint repeats the current layout). Shared so every binding
 * resolves the face click the same way.
 */
export declare function resolveInsertSlideLayout(layouts: readonly InsertSlideLayout[], requested: string | null, currentPath?: string): InsertSlideLayout | undefined;
/** The Table grid's size (PowerPoint's picker is 10 columns by 8 rows). */
export declare const INSERT_TABLE_MAX: {
    readonly rows: 8;
    readonly columns: 10;
};
export interface RibbonGraphicTarget {
    slides: readonly PptxSlide[];
    slideIndex: number;
    canvasSize: CanvasSize;
    themeColors?: Record<string, string> | undefined;
    insert: (element: PptxElement) => void;
    /** Insert with the native selection, history and inline editing transaction. */
    insertTextBox?: ((bounds: TextBoxBounds) => void) | undefined;
    commitSlides?: ((slides: PptxSlide[]) => void) | undefined;
    sections: readonly PptxSection[];
    insertSummary?: ((mutation: SummaryZoomMutation) => void) | undefined;
    importSlides?: ((source: ArrayBuffer, indexes: readonly number[]) => Promise<void>) | undefined;
}
export type RibbonGraphic = 'icons' | 'symbol' | 'wordArt' | 'forms' | 'cameo';
export declare function slideHasCameo(slide: PptxSlide | undefined): boolean;
export type RibbonZoom = 'slide' | 'section' | 'summary';
export type RibbonInsertWorkflow = 'screenshot' | 'screenClipping' | 'screenRecording' | 'photoAlbum' | 'reuseSlides' | 'model3d' | 'object';
export type RibbonInsertField = 'slidenum' | 'datetime' | 'header' | 'footer';
/**
 * Controlled Insert tab state. Native viewers own the selections, every document
 * mutation, the file/shape/SmartArt/equation/hyperlink dialogs and history.
 */
export interface RibbonInsertState {
    editable: boolean;
    /** A hyperlink always attaches to something, so Link tracks the selection. */
    hasSelection: boolean;
    /** The shape preset staged in the Shape picker. */
    shapeType: string;
    /** The chart entry staged in the Chart picker. */
    chartKind: string;
    /** The armed Freeform: Shape / Curve tool. */
    activeFreeformTool?: string | null;
    /** Visible Freeform tools; empty hides the buttons (host customization). */
    freeformTools?: readonly string[];
    /** Hosts without these capabilities hide the control instead of showing a dead one. */
    chartAvailable?: boolean;
    fieldAvailable?: boolean;
    headerFooterAvailable?: boolean;
    /**
     * Capabilities a host opts into. A control whose capability is missing stays visible but
     * disabled with an honest tooltip, as Office does for what a document cannot do.
     */
    newSlideAvailable?: boolean;
    commentAvailable?: boolean;
    /** The host can open the Slide Templates dialog: New Slide's menu then always ends with it. */
    slideTemplatesAvailable?: boolean;
    /** The host mounts the Insert Chart dialog: the Chart menu then ends with "Insert Chart...". */
    chartDialogAvailable?: boolean;
    /** The layouts New Slide offers; empty leaves the gallery out and inserts the host default. */
    layouts?: readonly InsertSlideLayout[];
    /** The active slide's layout, marked in the New Slide gallery. */
    currentLayoutPath?: string;
    /** Hosts supply a fresh target so async pickers cannot apply to a slide opened later. */
    getGraphicTarget?: (() => RibbonGraphicTarget | undefined) | undefined;
    translate?: Translator;
}
export type RibbonInsertIntent = {
    kind: 'command';
    value: RibbonInsertCommand;
} | {
    kind: 'shapeType';
    value: string;
} | {
    kind: 'shape';
    value: string;
} | {
    kind: 'chartType';
    value: string;
} | {
    kind: 'chart';
    value: string;
} | {
    kind: 'freeform';
    value: string | null;
} | {
    kind: 'actionButton';
    value: string;
} | {
    kind: 'field';
    value: RibbonInsertField;
}
/** New Slide; the layout path, or null for the host's default (the active slide's layout). */
 | {
    kind: 'newSlide';
    value: string | null;
}
/** Slide Templates... at the end of New Slide's menu: the host opens its dialog. */
 | {
    kind: 'slideTemplates';
}
/** Insert Chart... at the end of the Chart menu: the host opens the Insert Chart dialog. */
 | {
    kind: 'chartDialog';
}
/** Insert Table from the grid picker: rows by columns. */
 | {
    kind: 'table';
    rows: number;
    columns: number;
};
export type GraphicInsertIntent = {
    kind: 'graphic';
    value: RibbonGraphic;
} | {
    kind: 'zoom';
    value: RibbonZoom;
} | {
    kind: 'workflow';
    value: RibbonInsertWorkflow;
};
export type RibbonInsertAction = RibbonInsertIntent | GraphicInsertIntent | {
    kind: 'drawTextBox';
} | {
    kind: 'addIns';
    value: 'getAddIns' | 'myAddIns';
};
export type InsertLabel = [key: string, fallback: string];
export interface InsertCommandSpec {
    command: RibbonInsertCommand;
    group: string;
    /** Public customization id; every Insert command has one in the catalogue. */
    control?: string;
    icon: string;
    label: InsertLabel;
    title: InsertLabel;
    /** The ScreenTip description under the title. */
    tip: InsertLabel;
}
export declare const INSERT_COMMANDS: readonly InsertCommandSpec[];
export declare const INSERT_FIELDS: readonly {
    id: RibbonInsertField;
    label: InsertLabel;
}[];
/** The groups in PowerPoint's order, with their captions. */
export declare const INSERT_GROUP_CAPTIONS: Readonly<Record<string, InsertLabel>>;
export declare function insertLabel(state: RibbonInsertState, label: InsertLabel, params?: Record<string, string | number>): string;
/** Reject malformed programmatic intents as well as disabled pointer/keyboard picks. */
export declare function canRequestInsert(state: RibbonInsertState, intent: RibbonInsertAction): boolean;
//# sourceMappingURL=ribbon-insert-state.d.ts.map