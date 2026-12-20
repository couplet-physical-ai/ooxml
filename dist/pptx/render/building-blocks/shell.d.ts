/**
 * The shell state every binding's building blocks report beside `actions`: the collaboration
 * shell projection (`shellState`, the shape a custom status bar reads) and the shared
 * `CollaborationState` (`collaborationState`, what `collaborationChange` carries). Each binding
 * reads the raw inputs from its own editor; the derivation, the idle value and the identity rule
 * (a new object only when something a shell shows changed) are here, once.
 *
 * @module render/building-blocks/shell
 */
import type { CollaborationShellInput, CollaborationShellState } from '../collaboration-shell-state.js';
import type { CollaborationState, CollaborationStateInput } from '../collaboration-state.js';
export interface BuildingBlockShell {
    /** Effective edit permission plus connection and presence counts (`describeCollaborationShellState`). */
    readonly shellState: CollaborationShellState;
    /** The shared `CollaborationState` of the session the blocks show; `COLLABORATION_OFF` when none. */
    readonly collaborationState: CollaborationState;
}
export interface BuildingBlockShellInput {
    readonly shell: CollaborationShellInput;
    /** The state the binding already reports (`collaborationChange`), or the input to build it from. */
    readonly collaboration: CollaborationState | CollaborationStateInput;
}
/** What the blocks report before a canvas mounts: view-only, not sharing. */
export declare const BUILDING_BLOCK_SHELL_IDLE: BuildingBlockShell;
export declare function describeBuildingBlockShell(input: BuildingBlockShellInput): BuildingBlockShell;
/** True when two shells show the same thing. */
export declare function buildingBlockShellsEqual(a: BuildingBlockShell, b: BuildingBlockShell): boolean;
/**
 * A view of the shell over `read`, returning the previous object while nothing a shell shows
 * changed (cursor moves alone keep it), so a `computed`, a signal or a getter re-renders only on
 * real changes. `read` returns null before a canvas mounts.
 */
export declare function createBuildingBlockShell(read: () => BuildingBlockShellInput | null): {
    current(): BuildingBlockShell;
};
//# sourceMappingURL=shell.d.ts.map