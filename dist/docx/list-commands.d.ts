import type { Command } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { DocumentModel, NumberingCatalog, NumberingLevelDefinition, NumberingPictureBullet } from 'ooxml-core/docx';
import { type HeadingListKind } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
export type ListKind = 'bullet' | 'decimal';
/** Classifies a paragraph's effective list kind from its numId/level, or `null` when not in a list. */
export declare function listKindOf(node: ProseMirrorNode, catalog: NumberingCatalog | undefined): ListKind | 'other' | null;
/** Whether every paragraph touched by the selection is already the requested list kind. */
export declare function selectionIsListKind(view: EditorView, kind: ListKind, catalog: NumberingCatalog | undefined): boolean;
/**
 * Toggles the requested list kind on every paragraph in the selection. The caller decides
 * `alreadyKind` (by checking `selectionIsListKind` against the live numbering catalog before
 * calling in): when true, numbering is removed from the selection; otherwise `ensureNumId` is
 * invoked to obtain a fresh, independent `numId` (the caller registers it in the numbering
 * catalog first) and it is applied to every selected paragraph, preserving any existing level.
 */
export declare function toggleList(view: EditorView, alreadyKind: boolean, ensureNumId: () => number): void;
/** Removes list numbering from every paragraph touched by the selection. */
export declare function removeList(view: EditorView): boolean;
/** Changes the outline level (`ilvl`, clamped 0..8) of every list paragraph touched by the selection. */
export declare function changeListLevel(view: EditorView, delta: 1 | -1): boolean;
/** Word behavior: pressing Enter on an empty list item ends the list instead of adding another item. */
export declare const exitListOnEmptyEnter: Command;
/** Tab/Shift+Tab inside a list item change its outline level; otherwise the command is a no-op. */
export declare const indentListItem: Command;
export declare const outdentListItem: Command;
export type ListAction = 'bullet' | 'number' | 'multilevel' | 'outline' | HeadingListKind | 'increaseLevel' | 'decreaseLevel' | 'remove';
/** A definition and all selected list paragraphs are applied through one history transaction. */
export declare function applyCustomList(view: EditorView, model: DocumentModel, levels: readonly NumberingLevelDefinition[]): void;
/** Starts a list whose bullets draw `picture` (a new `numPicBullet`; bytes are staged as media). */
export declare function applyPictureBulletList(view: EditorView, model: DocumentModel, picture: Omit<NumberingPictureBullet, 'id'>): void;
/**
 * Runs a Home > Paragraph list command. Applying a new list adds a fresh numbering definition to
 * `model.numberingCatalog` so unrelated lists never share counters.
 */
export declare function runListAction(view: EditorView, key: ListAction, model: DocumentModel): void;
