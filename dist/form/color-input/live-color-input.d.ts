/**
 * Live preview for a native colour input (`<input type="color">`), decided once for every
 * binding.
 *
 * The picker fires `input` for every shade a drag passes and `change` once the pick settles
 * (and in some browsers no `change` at all when the pick ends where it started, or on Escape).
 * PowerPoint shows each shade on the slide while the user drags and makes the settled pick ONE
 * undo step and ONE Recent Colors entry. A binding that applied every shade through its normal
 * edit path recorded one undo step per shade; one that applied only on `change` showed nothing
 * until the picker closed. This controller is the rule between the two:
 *
 * - `input`: show the shade live, with no undo step, dirty flag or recent colour;
 * - `change`, or `blur` for a drag no `change` ended: put back what the previews changed, then
 *   commit the settled colour through the binding's normal edit path, so its one undo step
 *   returns to the colour from before the drag, and add it to the recent colours. A pick that
 *   settles where the drag started is no edit at all: the previews are put back (theme ref
 *   included) and no undo step is recorded. A `change` there is still the user's pick, so its
 *   colour goes into the recent colours like any other; a `blur` there is not a pick (an
 *   Escape, a drag back to the start), so it records nothing.
 *
 * The previews own only the leaves they wrote (`shapeStyle.fillColor`, its theme ref, ...),
 * each remembered with the value it had before the drag. Putting a drag back and committing
 * its pick are both rebased on the target as it is NOW: only those leaves go back, and the
 * commit is built on the result, so an edit another hand made to the same element during the
 * drag (a collaborator's line width, an assistant's text) survives, and the undo step returns
 * to a state that existed.
 *
 * A drag belongs to one target (`key`, the element). It carries over to the next event only
 * while the control edits that target and the model still shows the drag's work: the value it
 * last read (a binding that has not re-rendered since), or a colour the drag itself put there.
 * When the control has moved to another target, the drag is put back on its own target as it
 * is then (`lookup`; the binding's writes are addressed by key; nothing is written if the
 * target is gone) and the event that ends it is dropped: a pick made in
 * a picker opened for one element never lands on another. When the target is the same but its
 * colour was changed by another hand (a theme swatch, an undo), the drag is dropped as it is,
 * since putting it back would overwrite that newer colour.
 *
 * @module render/live-color-input
 */
/** What a colour control edits at the moment of an event. */
export interface LiveColorSource<T> {
    /** The edited target's identity (the element id). A drag never crosses targets. */
    readonly key: string;
    /** The colour the control shows now. */
    readonly color: string;
    /** The target as the binding holds it now: the element, or the style a field reads. */
    readonly value: T;
}
/** What a binding gives {@link createLiveColorInput}; called afresh on every event. */
export interface LiveColorInputOptions<T, P extends object> {
    /** The control's target now, or `undefined` when nothing can be edited. */
    read(): LiveColorSource<T> | undefined;
    /** The patch that sets `hex` on `value`; `undefined` when `value` cannot take a colour. */
    patch(value: T, hex: string): P | undefined;
    /**
     * The target `key` as the model holds it now (the element by id, or the style a field
     * reads on it), or `undefined` when it is gone: what a drag the control has left is put
     * back on. A drag whose target cannot be found is not put back at all.
     */
    lookup(key: string): T | undefined;
    /**
     * Merge `patch` into the target `key` live: no undo step, dirty flag or recent colour. `key`
     * can name a target the control has left, when the drag started there is put back.
     */
    preview(patch: P, key: string): void;
    /**
     * Merge the settled pick into the current target `key` through the normal edit path: ONE
     * undo step and the dirty flag. The drag is already put back and `patch` is built on it.
     */
    commit(patch: P, key: string, hex: string): void;
    /**
     * Add `hex` to the recent colours: with every commit (just before it), and for a `change`
     * that settles on the colour the drag started from (a pick, though not an edit).
     */
    remember(hex: string): void;
}
/** The native events of one colour input, each with the input's current value. */
export interface LiveColorInput {
    /** An `input` event: one shade of a drag. */
    input(hex: string): void;
    /** A `change` event: the pick settled. */
    change(hex: string): void;
    /** A `blur` event: settles a drag no `change` ended, at the value the input shows. */
    blur(hex: string): void;
}
/** Build the controller for one colour input. */
export declare function createLiveColorInput<T, P extends object>(options: LiveColorInputOptions<T, P>): LiveColorInput;
/**
 * Route a native colour input's DOM `input`, `change` or `blur` event to `control`, with the
 * value the input shows. Any other event, or an input without a value, is ignored.
 */
export declare function handleLiveColorEvent(control: LiveColorInput, event: Event): void;
