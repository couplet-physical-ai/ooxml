/**
 * The one definition of what the canvas context menu contains.
 *
 * The five menus were written five times from scratch rather than ported from a
 * single item list, and their command sets drifted exactly as you would expect:
 * Vue had no Bring to Front, Angular had no Edit Hyperlink or Group, Svelte had
 * no table commands at all, and Vanilla had no menu whatsoever. Nothing crashes
 * when a binding omits a command, so each omission was only ever discoverable by
 * the user who right-clicked expecting it.
 *
 * This module owns the command ids, their labels, their order, the separators
 * between the groups, and the rules deciding which are offered. A binding
 * supplies the context (what was clicked, what is selected) and renders the
 * result; it does not decide what is in the menu. Adding a command here adds it
 * to all five at once, which is the point.
 *
 * The operations themselves stay in the bindings: each already owns clipboard,
 * z-order, grouping, comments, hyperlink and table mutation, and routing them is
 * a switch over {@link ContextMenuCommandId}.
 *
 * @module render/context-menu-commands
 */
import type { PptxTableData } from 'ooxml-core/pptx';
import type { EditPointsAvailability } from './edit-points/edit-points-availability.js';
import type { MergeShapesCommandId } from './merge-shapes/merge-shapes-menu.js';
import type { CellCoord } from './table-merge.js';
/**
 * A merge-aware range includes hidden continuation cells. Count visible
 * anchors, not those logical slots, when choosing between Merge and Split.
 * Raw-only tables retain coordinate-based selection when no model is available.
 */
export declare function hasMultipleSelectedTableCells(cells: readonly CellCoord[] | undefined, tableData?: PptxTableData): boolean;
/** Every command a canvas context menu can offer, in no particular order. */
export type ContextMenuCommandId = 'copy' | 'cut' | 'paste' | 'duplicate' | 'edit-text' | 'edit-points' | 'bring-forward' | 'send-backward' | 'bring-front' | 'send-back' | 'ai-ask' | 'ai-fix' | 'comment' | 'hyperlink' | 'table-insert-row-above' | 'table-insert-row-below' | 'table-delete-row' | 'table-insert-col-left' | 'table-insert-col-right' | 'table-delete-col' | 'table-merge-selected' | 'table-merge-right' | 'table-merge-down' | 'table-split' | 'group' | 'ungroup' | 'crop' | MergeShapesCommandId | 'save-as-picture' | 'edit-alt-text' | 'size-and-position' | 'format-shape' | 'format-chart-element' | 'delete';
/** One rendered entry: a command, plus how it is presented. */
export interface ContextMenuEntry {
    id: ContextMenuCommandId;
    /** i18n key; the binding translates it with its own translator. */
    labelKey: string;
    /** Draw a rule above this entry (it opens a new group of commands). */
    separatorBefore?: boolean;
    /** Destructive: tinted red, as PowerPoint tints Delete. */
    danger?: boolean;
    /** Offered but not usable right now (greyed out, still announced). */
    disabled?: boolean;
}
/** The table cell the menu was opened on, when it was opened on one. */
export interface ContextMenuTableContext {
    /** Two or more visible cells are selected, so the merge is a block merge. */
    hasMultiCellSelection: boolean;
    /** The cell already spans, so it can be split but not merged again. */
    isMergedCell: boolean;
}
/** What the menu is being opened on. */
export interface ContextMenuContext {
    /** `PptxElement['type']` of the right-clicked element, when known. */
    elementType?: string | null;
    /** The table cell context, or null when this is not a table cell. */
    table?: ContextMenuTableContext | null;
    /** Two or more elements are selected, so they can be grouped. */
    hasMultiSelection?: boolean;
    /**
     * `a:spLocks/@noGrp` on any selected element (Group) or `a:grpSpLocks/@noGrp`
     * on the right-clicked group itself (Ungroup) rejects the whole attempt.
     * Omit when the binding has not computed it yet; the entry is then offered
     * enabled, same as before this field existed.
     */
    selectionGroupable?: boolean;
    /** The AI assistant is configured by the host. */
    aiEnabled?: boolean;
    /**
     * Two or more mergeable shapes are selected (shared `canMergeShapes`), so
     * the five Merge Shapes entries are offered.
     */
    canMergeShapes?: boolean;
    /**
     * For a picture: whether it may be cropped (shared `canCropElement`).
     * Omitted means croppable; false greys Crop out (`a:picLocks/@noCrop`).
     */
    canCrop?: boolean;
    /**
     * Whether there is anything to paste. Omit when the binding does not track
     * it: Paste is then offered enabled, which is what React has always done.
     */
    hasClipboard?: boolean;
    /**
     * Edit Points for the right-clicked element, from
     * `resolveEditPointsAvailability`: offered when `available`, greyed out when
     * `locked` (`a:spLocks/@noEditPoints`), absent otherwise. Omit when the
     * binding does not support Edit Points.
     */
    editPoints?: EditPointsAvailability;
    /**
     * For a chart: the element the menu was opened on (`chartFormatTargetFromEvent`),
     * which names the format entry ("Format Data Series..."). Omitted means the chart area.
     */
    chartFormatTarget?: string | null;
}
/** The i18n key for a command, so a binding never spells one out itself. */
export declare function contextMenuLabelKey(id: ContextMenuCommandId): string;
/**
 * The menu for `context`, in order, separators included.
 *
 * Group is offered only on a multi-selection and Ungroup only on a group, which
 * is how PowerPoint behaves and how React has always behaved: a permanently
 * present, permanently greyed Group is noise on a single shape.
 */
export declare function buildContextMenuEntries(context?: ContextMenuContext): ContextMenuEntry[];
//# sourceMappingURL=context-menu-commands.d.ts.map