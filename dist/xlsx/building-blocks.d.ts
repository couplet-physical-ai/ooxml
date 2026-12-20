import type { EditorCore } from './editor-core.js';
import { type HorizontalAlignment } from 'ooxml-core/xlsx';
import type { ContextMenuKind } from './surface-workflows.js';
/** Commands always re-read permission and commit cell input before changing their target. */
export declare function spreadsheetToolbarProps(core: EditorCore): {
    bold: boolean | null;
    italic: boolean | null;
    underline: boolean | null;
    fontFamily: string | null;
    fontSize: number | null;
    alignment: string | null;
    numberFormat: string | null;
    formattingComplete: boolean;
    enabled: {
        bold: boolean;
        italic: boolean;
        underline: boolean;
        fontFamily: boolean;
        fontSize: boolean;
        alignment: boolean;
        numberFormat: boolean;
        undo: boolean;
        redo: boolean;
        openShareDialog: boolean;
        settings: boolean;
        formatCells: boolean;
        findReplace: boolean;
        insertFunction: boolean;
        /** The host owns the validation alert; false means a refused edit just stays open (Retry). */
        validationAlert: boolean;
        /** The host replaces the native context menus (`onContextMenu`). */
        contextMenu: boolean;
        /** Finding needs no edit rights and no host callback. */
        find: boolean;
        replace: boolean;
        applyFormatCells: boolean;
        insertFunctionCall: boolean;
    };
    /**
     * The same actions as `enabled`, with the reason each one cannot run now (`not-ready`,
     * `read-only`, `protected`, `hidden`, `nothing-to-undo`, `no-host-action`, ...): codes, not
     * text, so a host shows its own message in its own language.
     */
    availability: import("./building-block-availability.js").SpreadsheetBlockAvailability;
    /**
     * The operations behind Format Cells, Find and Replace and Insert Function, usable without
     * the matching `onOpen...` callback. Each re-reads read-only state, protection and the
     * pending cell edit when it runs.
     */
    workflows: {
        formatCells: import("./surface-workflows.js").FormatCellsOperations;
        find: import("./surface-workflows.js").FindOperations;
        insertFunction: import("./surface-workflows.js").InsertFunctionOperations;
    };
    /**
     * The entries of a context menu as data, with an `execute(id)` that re-checks the item when
     * it runs. `sheet` is the tab a `tab` menu is for. Entries whose command is not available in
     * surface mode are listed with `enabled: false`.
     */
    contextMenu: (menu: ContextMenuKind, sheet?: number) => import("./surface-workflows.js").ContextMenuModel;
    labels: {
        [k: string]: string;
    };
    /** The choices a font, size, alignment or number format control can offer. */
    options: {
        fontFamilies: string[];
        fontSizes: number[];
        alignments: {
            value: "center" | "left" | "right";
            label: string;
        }[];
        numberFormats: {
            value: string;
            label: string;
        }[];
    };
    canEdit: boolean;
    /** Unsaved changes since the last load, save or `markClean()`. */
    dirty: boolean;
    /** Sharing state: whether a room is joined, who is in it and how the connection is. */
    collaboration: import("ooxml-core/collab").CollaborationState;
    /** The validation message of the cell edit in progress, or null. Cleared as the draft changes. */
    editError: string | null;
    selection: string;
    activeCell: string;
    activeSheet: number;
    editing: boolean;
    editMode: import("ooxml-core/xlsx/ui").EditMode;
    formulaCaret: number;
    sheets: {
        name: string;
        index: number;
        state: import("ooxml-core/xlsx").SheetState;
    }[];
    canUndo: boolean;
    canRedo: boolean;
    formula: string;
    onBold: () => Promise<boolean>;
    onItalic: () => Promise<boolean>;
    onUnderline: () => Promise<boolean>;
    onFontFamilyChange: (family: string) => Promise<boolean>;
    onFontSizeChange: (size: number) => Promise<boolean>;
    onNumberFormatChange: (format: string) => Promise<boolean>;
    onAlignmentChange: (alignment: HorizontalAlignment) => Promise<boolean>;
    onUndo: () => Promise<boolean>;
    onRedo: () => Promise<boolean>;
    onOpenShareDialog: () => Promise<boolean>;
    onOpenSettings: () => Promise<boolean>;
    onOpenFormatCells: () => Promise<boolean>;
    onOpenFindReplace: () => Promise<boolean>;
    onOpenInsertFunction: () => Promise<boolean>;
    onSelect: (ref: string) => boolean;
    onSheetChange: (index: number) => boolean;
    onFormulaInput: (text: string, caret?: number) => boolean;
    onFormulaChange: (text: string) => boolean;
    onCancelEdit: () => void;
    commitEdit: () => boolean;
};
export type SpreadsheetToolbarProps = ReturnType<typeof spreadsheetToolbarProps>;
