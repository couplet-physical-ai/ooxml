import type { EditGeometry, EditHandleRef, EditNodeRef, EditSegmentRef } from './edit-points-types.js';
/** What a pointer event landed on. */
export type EditPointsTarget = {
    kind: 'node';
    ref: EditNodeRef;
} | {
    kind: 'handle';
    ref: EditHandleRef;
} | {
    kind: 'segment';
    ref: EditSegmentRef;
} | {
    kind: 'background';
};
/** DOM attribute a binding puts the target id on. */
export declare const EDIT_POINTS_TARGET_ATTR = "data-pptx-edit-points-target";
/** The target id string for `target`. */
export declare function formatEditPointsTarget(target: EditPointsTarget): string;
/** Parse a target id (anything unrecognised is the background). */
export declare function parseEditPointsTarget(id: string | null | undefined): EditPointsTarget;
/** Every command the Edit Points right-click menu can offer. */
export type EditPointsCommandId = 'add-point' | 'delete-point' | 'delete-segment' | 'open-path' | 'close-path' | 'smooth-point' | 'straight-point' | 'corner-point' | 'straight-segment' | 'curved-segment' | 'exit';
/** Every command id, in menu order (the customisation catalogue reads this). */
export declare const EDIT_POINTS_COMMAND_IDS: readonly EditPointsCommandId[];
/** The i18n key for a command. */
export declare function editPointsCommandLabelKey(id: EditPointsCommandId): string;
/** One rendered menu entry. */
export interface EditPointsMenuEntry {
    id: EditPointsCommandId;
    labelKey: string;
    separatorBefore?: boolean;
    disabled?: boolean;
    /** Radio-style check (the vertex's current type, the segment's kind). */
    checked?: boolean;
}
/**
 * The menu for a right-click on `target`, or `null` when it opens no menu
 * (the background, a handle). `hidden` removes host-hidden commands.
 */
export declare function buildEditPointsMenu(geometry: EditGeometry, target: EditPointsTarget, hidden?: ReadonlySet<EditPointsCommandId>): EditPointsMenuEntry[] | null;
//# sourceMappingURL=edit-points-menu.d.ts.map