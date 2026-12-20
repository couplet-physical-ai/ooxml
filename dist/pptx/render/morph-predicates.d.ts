/**
 * Shared evidence predicates for the morph matching passes.
 *
 * These answer the questions every pass asks before pairing two elements: do
 * they SAY different things (`differentText`), do their `!!` morph names
 * disagree (`conflictingMorphNames`), what media do they paint, how far apart
 * do they sit, and do they look alike (`appearanceSignature`). The passes in
 * `morph-heuristics` combine them; `morph-matching` reuses the two vetoes for
 * its own gates.
 *
 * Everything here is pure.
 *
 * @module render/morph-predicates
 */
import type { PptxElement } from 'ooxml-core/pptx';
/**
 * Whether two elements both carry text, and carry DIFFERENT text.
 *
 * Used to veto a purely positional or appearance-based match:
 * same-place-different-words is the signature of a rebuilt panel, not of one
 * object that moved. Whitespace is normalised so a reflowed line break does
 * not read as a different string.
 */
export declare function differentText(a: PptxElement, b: PptxElement): boolean;
/**
 * Whether two elements both carry an explicit `!!` morph name and those names
 * DIFFER.
 *
 * The `!!` prefix is the author telling PowerPoint which shapes are the same
 * object across slides, so two different `!!` names are a statement that these
 * two are NOT (pass 1 already paired every side that agreed). Letting such a
 * pair fall through to a weaker signal lets an off-canvas box fly in from
 * off-stage - the "mystery box" of issue #144. Mirrors the `a16:creationId`
 * rule in pass 2b: evidence of identity that disagrees is evidence of
 * difference.
 */
export declare function conflictingMorphNames(a: PptxElement, b: PptxElement): boolean;
/**
 * The media part an image/picture element paints (path, else data URL). An SVG
 * picture is named by its SVG part: its raster is only a fallback, and new SVG
 * pictures can share one placeholder raster.
 */
export declare function mediaIdentity(el: PptxElement): string | undefined;
/** Euclidean distance between two elements' top-left corners (slide space). */
export declare function centreDistance(a: PptxElement, b: PptxElement): number;
/**
 * Whether both elements are pictures painting provably different images. Two
 * nearby pictures of different artwork are not the same object, and pairing
 * them spins and stretches one into the other (a rotated icon turning into an
 * unrelated flat picture). Unknown media on either side vetoes nothing.
 */
export declare function differentMedia(a: PptxElement, b: PptxElement): boolean;
/** Whether two elements are the same kind of picture painting the same media. */
export declare function sameMediaPicture(a: PptxElement, b: PptxElement): boolean;
/** The `shapeStyle` paint fields that decide what an element looks like. */
export declare const APPEARANCE_KEYS: readonly ['fillMode', 'fillColor', 'fillOpacity', 'strokeColor', 'strokeWidth', 'strokeOpacity', 'strokeDash'];
/**
 * Whether the element DECLARES paint (an explicit fill or stroke). The twin
 * pass requires this: two default, unstyled shapes are interchangeable
 * background debris on any slide, and pairing them is how off-stage boxes
 * come flying in (the "mystery box" class of bug). A shape whose author
 * picked a fill and a line and then moved it is a deliberate object.
 */
export declare function hasDeclaredPaint(el: PptxElement): boolean;
/**
 * A canonical string for everything an element LOOKS like (discriminant,
 * geometry preset, resolved fill/stroke paint, media). Two elements with
 * equal signatures are visually interchangeable apart from where they sit.
 */
export declare function appearanceSignature(el: PptxElement): string;
/**
 * Whether the proximity pass would accept `a` and `b` as a pair: the same
 * type, within `PROXIMITY_THRESHOLD`, boxes no more than
 * `PROXIMITY_SIZE_RATIO_LIMIT` apart on either axis, and neither veto firing.
 * Shared by that pass and by the distance-agnostic passes' rival check, so the
 * two can never disagree about what "a counterpart in place" is.
 */
export declare function proximityAccepts(a: PptxElement, b: PptxElement): boolean;
/**
 * Whether a distance-agnostic pairing of `fromEl` with `toEl` would steal an
 * element from a CLOSER counterpart the proximity pass accepts, on either side.
 *
 * The twin passes exist to carry an object across a distance proximity cannot
 * reach (a panel parked off-stage), not to overrule a counterpart sitting in
 * place. Without this, the issue #34 wheel deck broke: its unselected wedges
 * share one fill and every wedge of an orientation shares one box, so the
 * identical-twin pass paired a wedge with its mirror across the wheel while
 * its own in-place counterpart (recoloured, because the selection moved there)
 * stood unclaimed, and every wedge swapped places from the third topic on.
 */
export declare function hasCloserProximityRival(fromEl: PptxElement, toEl: PptxElement, fromElements: readonly PptxElement[], toElements: readonly PptxElement[], usedFrom: ReadonlySet<string>, usedTo: ReadonlySet<string>): boolean;
//# sourceMappingURL=morph-predicates.d.ts.map