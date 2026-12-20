/**
 * Decoration sets for long documents. ProseMirror's view (1.43, pinned) does two things in time
 * proportional to the number of top-level nodes times the number of decorations: building a set
 * (each top-level node scans every decoration for its own) and handing each top-level node its
 * share on every redraw (each one scans every decoration on the top level). One node decoration
 * per paragraph made both quadratic: tens of milliseconds a keystroke at 3,000 paragraphs.
 *
 * These helpers build the same tree in one sorted pass and look children up without that scan.
 * They read the set's internal `local` and `children` arrays, which the pinned version has; where
 * they are missing, both fall back to ProseMirror's own behaviour. `decoration-tree.test.ts`
 * checks the result against `DecorationSet.create` and the plain lookup.
 *
 * @module docx/decoration-tree
 */
import type { Node } from 'prosemirror-model';
import { DecorationSet, type Decoration } from 'prosemirror-view';
/**
 * `DecorationSet.create(doc, decorations)`, in one sorted pass over the document's top-level
 * nodes. A decoration `create` would drop (a node decoration not covering exactly one node, an
 * empty inline one) hands the whole build to `create`.
 */
export declare function createDecorationSet(doc: Node, decorations: Decoration[]): DecorationSet;
/**
 * `set.remove(stale)`, for decorations `find` returned. ProseMirror compares each decoration to
 * remove with every top-level one by value, attributes included: thousands of comparisons a
 * paragraph when each holds a node decoration. `find` copies a top-level decoration keeping its
 * type object, so those are matched by type and range instead; nested ones go to `remove`, which
 * finds them through the child they lie in.
 */
export declare function removeDecorations(set: DecorationSet, stale: readonly Decoration[]): DecorationSet;
/**
 * `set`, giving each top-level node its decorations from the nested ones alone. The view asks
 * for them by scanning the top-level decorations for inline ones that reach into the node; a set
 * whose top level holds only node and widget decorations (one per paragraph, say) has none, so
 * the scan is skipped. A set with inline decorations on the top level is returned as it is.
 */
export declare function withChildLookup(set: DecorationSet): DecorationSet;
