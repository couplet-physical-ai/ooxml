/**
 * What a click during a running slide show actually MEANS.
 *
 * PowerPoint gives an on-slide click three possible readings, in priority
 * order:
 *
 *  1. The click landed on a shape carrying an Action Setting
 *     (`a:hlinkClick` on `p:cNvPr`, i.e. `PptxElement.actionClick`). The
 *     action runs; the show does NOT step on.
 *  2. The click landed on live content that owns its own click (a real
 *     hyperlink, media transport, show chrome). Nothing navigates.
 *  3. Anything else is PowerPoint's "On Mouse Click" advance.
 *
 * Only React implemented (1), and it did so inside its own JSX by calling
 * `stopPropagation` on the element's `onClick`. The other four bindings had no
 * element-level action handler at all, so on the reporter's deck
 * (`e2e/fixtures/solution-explorer.pptx`, a wheel of eight
 * `ppaction://hlinksldjump` slices) clicking ANY slice stepped the show to the
 * next slide instead of jumping to the slice's own slide: the red arrow in the
 * hub swept to the wrong position every time, which reads as "clicking the
 * slices is broken and the arrow does not move properly".
 *
 * The rule therefore lives here, keyed off the `data-element-id` attribute all
 * five bindings already stamp, so a binding wires one call into the handler it
 * already has instead of re-deriving PowerPoint's precedence.
 *
 * @module render/presentation-action
 */
import type { PptxAction, PptxElement, PptxSlide } from 'ooxml-core/pptx';
/** True when the action is PowerPoint's explicit "do nothing" verb. */
export declare function isNoOpPresentationAction(action: PptxAction | undefined): boolean;
/**
 * What running an action asks the show to do, expressed without reference to
 * any binding's navigation API.
 *
 * `move` is deliberately distinct from `goToSlide`: PowerPoint's Next/Previous
 * verbs step through the SHOW ORDER (custom show membership minus hidden
 * slides), which only a binding's own navigator knows.
 *
 * The five wave-4 additions (`lastViewed`, `customShow`, `openFile`,
 * `openPresentation`, `playMedia`, `oleVerb`) all name something only a
 * binding's own show navigator can carry out - which slide the audience saw
 * last, which show is "the" custom show `id`, how to prompt for or stream an
 * external file, how to embed another presentation, which media element to
 * toggle, which OLE verb to run - so they are classified here and left for
 * {@link PresentationActionRunner}'s optional callbacks to perform.
 */
export type PresentationActionIntent = {
    kind: 'goToSlide';
    slideIndex: number;
} | {
    kind: 'move';
    direction: 1 | -1;
} | {
    kind: 'endShow';
} | {
    kind: 'openUrl';
    url: string;
}
/** `ppaction://hlinkshowjump?jump=lastslideviewed`: back to the last slide the audience saw. */
 | {
    kind: 'lastViewed';
}
/** `ppaction://customshow?id=<id>[&return=true]`. */
 | {
    kind: 'customShow';
    customShowId: string;
    returnAfter: boolean;
}
/** `ppaction://hlinkfile`: `target` is the relationship's resolved external path. */
 | {
    kind: 'openFile';
    target: string;
}
/** `ppaction://hlinkpres`: `target` is the relationship's resolved external path. */
 | {
    kind: 'openPresentation';
    target: string;
}
/** `ppaction://media`: play (or toggle) the acting element's own embedded media. */
 | {
    kind: 'playMedia';
    elementId?: string;
}
/** `ppaction://ole?verb=<n>`: run a numbered OLE verb on the acting element's embedded object. */
 | {
    kind: 'oleVerb';
    verb: number;
    elementId?: string;
}
/**
 * `ppaction://program`: PowerPoint's "Run program" action. `target` is the
 * free-text "Program to run:" string the author typed (path and arguments
 * are ONE opaque string; OOXML has no separate arguments field), resolved
 * by core at parse time exactly like {@link PresentationActionRunner.openFile}'s
 * target. A browser cannot launch a local executable, so a binding's
 * {@link PresentationActionRunner.runProgram} callback is expected to show
 * the presenter a non-blocking notice naming the command rather than
 * attempting to run it.
 */
 | {
    kind: 'runProgram';
    target: string;
} | {
    kind: 'none';
};
/** A resolved action: what to navigate, plus any sound to play alongside. */
export interface PresentationActionResolution {
    intent: PresentationActionIntent;
    /** `a:snd` attached to the action, to play as the action runs. */
    soundPath?: string;
}
export interface ResolvePresentationActionOptions {
    /** Total slides in the deck, used to clamp a jump target. */
    slideCount: number;
    /**
     * The element the action is running against, when known. Only used for
     * the two intents that act on the clicked element ITSELF rather than a
     * navigation target: `ppaction://media`'s `playMedia` (the element's own
     * embedded media) and `ppaction://ole`'s `oleVerb` (its embedded object).
     */
    elementId?: string;
}
/**
 * Turn a parsed `PptxAction` into the navigation the show must perform.
 *
 * An explicit `targetSlideIndex` wins: core resolves `ppaction://hlinksldjump`
 * against the slide's relationships at parse time, so by the time it reaches a
 * viewer the r:id has already become an index. The `hlinkshowjump` verbs
 * (first / last / next / previous / end show) are matched on the action string,
 * and anything left carrying a URL opens externally.
 */
export declare function resolvePresentationAction(action: PptxAction | undefined, options: ResolvePresentationActionOptions): PresentationActionResolution;
/** Every element on a slide, group children included, in document order. */
export declare function flattenSlideElements(elements: readonly PptxElement[] | undefined): PptxElement[];
/** The element a click landed on, and the action it carries. */
export interface PresentationActionTarget {
    elementId: string;
    action: PptxAction;
}
/**
 * Walk up from a click target to the innermost rendered element carrying a
 * click action.
 *
 * The walk continues past an element with no action rather than stopping at
 * the first `[data-element-id]`: a hyperlinked shape inside a group paints its
 * children as their own elements, so the deepest node under the pointer is
 * usually a child of the shape that owns the action.
 */
export declare function findPresentationActionTarget(target: unknown, slide: PptxSlide | undefined): PresentationActionTarget | undefined;
/**
 * The navigation a binding must expose for {@link runPresentationAction} to
 * drive. Every member maps onto something each viewer already has, so wiring an
 * action costs one call rather than a re-implementation of the verb table.
 */
export interface PresentationActionRunner {
    /** Jump to a deck index (already clamped). */
    goToSlide: (slideIndex: number) => void;
    /** Step the SHOW ORDER forward / backward, as Next and Previous do. */
    move: (direction: 1 | -1) => void;
    /** Leave the show. */
    endShow: () => void;
    /** Play the action's click sound, when the binding supports one. */
    playSound?: (soundPath: string) => void;
    /**
     * Trust Center gate for an on-slide action that opens an external URL
     * (Options > Trust Center > "Confirm before opening external hyperlinks").
     * Called with the resolved URL before it is opened; returning `false`
     * blocks the navigation. It may answer later (an in-app dialog): the URL
     * then opens once the promise resolves true. Omitted (or unset) opens unconditionally, matching
     * the pre-existing behavior for a binding that has not wired the gate yet.
     */
    confirmUrl?: (url: string) => boolean | Promise<boolean>;
    /**
     * `ppaction://hlinkshowjump?jump=lastslideviewed`: jump back to the last
     * slide the audience actually saw (not necessarily the previous slide in
     * deck order - the show may have branched via a custom show or an action
     * button). Omitted: the click is still spent (see below), just with no
     * navigation performed.
     */
    lastViewed?: () => void;
    /**
     * `ppaction://customshow?id=<id>[&return=true]`: run the named custom
     * show. `customShowId` is the raw `id` from the action string (an index
     * into `PptxPresentationProperties`' custom-show list, byte-for-byte as
     * PowerPoint wrote it - a binding resolves it against its own custom-show
     * data). `returnAfter` is PowerPoint's "Resume last slide viewed after
     * showing this custom show" checkbox.
     */
    customShow?: (customShowId: string, returnAfter: boolean) => void;
    /**
     * `ppaction://hlinkfile`: open an external file. `target` is the
     * relationship's resolved path/URL, exactly as `PptxAction.url` carries it
     * (core resolves the `r:id` at parse time; nothing further to resolve
     * here).
     */
    openFile?: (target: string) => void;
    /**
     * `ppaction://hlinkpres`: open another presentation. `target` is the
     * relationship's resolved path/URL, same as {@link openFile}.
     */
    openPresentation?: (target: string) => void;
    /**
     * `ppaction://media`: play (or toggle) the CLICKED element's own embedded
     * media, as opposed to a `media` element's normal inline transport
     * controls. `elementId` is the element the click landed on
     * ({@link ResolvePresentationActionOptions.elementId}), when the caller
     * supplied one.
     */
    playMedia?: (elementId: string | undefined) => void;
    /**
     * `ppaction://ole?verb=<n>`: run a numbered OLE verb (e.g. `-1` = primary
     * verb, `0` = "Edit") on the clicked element's embedded OLE object.
     * `elementId` is the element the click landed on, the same way `playMedia`
     * receives it; a browser cannot run the verb inside the owning
     * application, so {@link resolveOleVerbTarget} maps it onto the one thing
     * it can do, open the embedded payload.
     */
    oleVerb?: (verb: number, elementId: string | undefined) => void;
    /**
     * `ppaction://program`: PowerPoint's "Run program" action. `target` is the
     * exact resolved command string (path plus whatever arguments the author
     * typed, as one opaque string). A browser cannot launch a local
     * executable, so a binding is expected to show a non-blocking notice
     * naming the command (see `buildRunProgramNotice` in
     * `pptx-viewer-shared`) rather than attempting to run it. Omitted: the
     * click is still spent (see below), just with no notice shown.
     */
    runProgram?: (target: string) => void;
}
/**
 * Resolve an action and perform it.
 *
 * A wave-4 intent (`lastViewed`, `customShow`, `openFile`,
 * `openPresentation`, `playMedia`, `oleVerb`) whose runner callback is
 * omitted still counts as spent: the shape carries a real action either way,
 * so the click must not ALSO fall through to click-to-advance just because
 * this particular binding has not wired that verb's navigator yet.
 *
 * @returns `true` when the action navigated (or opened a URL), so the caller
 *   knows the click is spent and must not also advance the show.
 */
export declare function runPresentationAction(action: PptxAction | undefined, options: ResolvePresentationActionOptions, runner: PresentationActionRunner): boolean;
/** How a binding must treat one click on a running show's stage. */
export type PresentationClickOutcome = {
    kind: 'action';
    elementId: string;
    action: PptxAction;
} | {
    kind: 'advance';
} | {
    kind: 'inert';
};
/**
 * Classify a click on the slide-show stage.
 *
 * `advance` still has to pass the slide's own `advanceOnClick` gate
 * ({@link isClickAdvanceAllowed}) and any pending animation builds; this only
 * decides whether the click REACHES the advance at all.
 */
export declare function resolvePresentationClick(target: unknown, slide: PptxSlide | undefined): PresentationClickOutcome;
/**
 * The one call a binding wires into the click handler it already has.
 *
 * Classifies the click, runs any on-slide action itself, and reports what is
 * left for the caller: only `'advance'` means "now do your click-to-advance"
 * (still subject to the slide's `advanceOnClick` gate and pending builds).
 *
 * @returns The click's classification: `'action'` (consumed here),
 *   `'advance'` (the caller's to handle), or `'inert'`.
 */
export declare function handlePresentationStageClick(target: unknown, slide: PptxSlide | undefined, options: ResolvePresentationActionOptions, runner: PresentationActionRunner): PresentationClickOutcome['kind'];
//# sourceMappingURL=presentation-action.d.ts.map