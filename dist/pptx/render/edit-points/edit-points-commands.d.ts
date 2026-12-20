import type { EditPointsCommandId, EditPointsTarget } from './edit-points-menu.js';
import type { EditGeometry, EditNodeRef } from './edit-points-types.js';
/** The outcome of a command: the new geometry and the vertex to select. */
export interface EditPointsCommandResult {
    geometry: EditGeometry;
    selected?: EditNodeRef | null;
}
/**
 * Run `id` against `target` (`t` is where on a segment the command applies,
 * for Add Point). `undefined` when the command does not apply.
 */
export declare function runEditPointsCommand(geometry: EditGeometry, id: EditPointsCommandId, target: EditPointsTarget, t?: number): EditPointsCommandResult | undefined;
//# sourceMappingURL=edit-points-commands.d.ts.map