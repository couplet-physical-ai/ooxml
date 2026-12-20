/**
 * Minimum-cost assignment for the same-media morph matching pass.
 *
 * When several pictures on one slide share a media part, the pass has to pick
 * one incoming counterpart per outgoing picture - and with a uniform shift
 * there can be equally-valid bijections whose TOTAL travel is identical, so
 * nearest-first greedy and cardinality-first augmenting paths cannot tell
 * them apart. This module solves the choice as a minimum-cost one-to-one
 * assignment (Kuhn-Munkres with potentials, O(k^3)) over every legal
 * same-media edge.
 *
 * Everything here is pure; `morph-heuristics` builds the candidate list and
 * consumes the result one-way.
 *
 * @module render/morph-media-assignment
 */
import type { PptxElement } from 'ooxml-core/pptx';
/**
 * One legal pairing edge of the media pass: an outgoing picture, an incoming
 * picture painting the same media part, how strongly they advertise the match
 * (same Selection Pane name beats unnamed) and how far apart they sit.
 */
export interface MediaCandidate {
    readonly to: PptxElement;
    readonly named: boolean;
    /** Centre-to-centre travel, in slide px. */
    readonly dist: number;
    /**
     * How unlike the two BOXES are (`|dw| + |dh|`, slide px). Summed with
     * `dist` on the same scale: a box mismatch costs as much as that many px of
     * travel, so it is a weight, not a tie-break.
     */
    readonly sizeDelta: number;
    /**
     * Index into the incoming slide's element list. Weighted at 1/1024 px, so
     * it only decides between candidates whose travel + box cost agree to
     * within a fraction of a px (exact ties under a uniform shift).
     */
    readonly toIndex: number;
}
/**
 * Cost of one candidate edge, lower is better.
 *
 * A same-name edge always beats an unnamed one (the penalty dwarfs any
 * on-slide distance); among edges of one kind, travel and box mismatch add
 * up in px; the incoming index (a power-of-two divisor stays binary-exact)
 * settles what is left, so the assignment is deterministic.
 */
export declare function mediaEdgeCost(candidate: MediaCandidate): number;
/** Penalty for pairing against a counterpart without the outgoing pane name. */
export declare const NAMED_EDGE_PENALTY = 1000000000;
/** Absent-edge cost, far above any attainable sum of real edge costs. */
export declare const ABSENT_EDGE_COST = 1000000000000;
/**
 * Solve the pass as a minimum-cost one-to-one assignment over every legal
 * same-media pairing edge.
 *
 * @returns For each outgoing id, the column assigned to it, expressed as an
 *          index into ITS OWN candidate array (`undefined` when the solver
 *          had to park it on padding, i.e. it stays unmatched).
 */
export declare function minCostMediaAssignment(candidatesOf: Map<string, MediaCandidate[]>): Map<string, number>;
/**
 * O(k^3) Kuhn-Munkres assignment (potential method) for a SQUARE cost matrix.
 *
 * @returns `columns[r]`, the 0-based column assigned to row r.
 */
export declare function hungarianAssignment(cost: readonly (readonly number[])[]): number[];
//# sourceMappingURL=morph-media-assignment.d.ts.map