/**
 * On-canvas affordances for an element that carries a PowerPoint Action Setting.
 *
 * PowerPoint's editing view tells the author, without a click, which shapes are
 * wired up: an action shape gets a marker, and hovering one shows where it goes.
 * The viewer mirrors that with two affordances:
 *
 *  - the **action indicator**, a small amber lightning badge pinned to the
 *    element's top-right corner whenever it owns an `a:hlinkClick` (click) or
 *    `a:hlinkHover` (mouse-over) action;
 *  - the **link tooltip**, a popover under the element naming the destination
 *    plus how to follow it.
 *
 * Both are AUTHORING chrome, so both are gated on the live editing canvas.
 * Painting them during a slide show would be wrong twice over: the audience
 * would see editor furniture, and the badge would sit on top of the very shape
 * the presenter is trying to click. `presenting` is therefore a hard veto, not
 * merely the absence of `canInteract`, because the four non-React bindings run
 * their presentation stage through the same renderer as the editing one.
 *
 * Only React drew either of them; the tooltip additionally existed in Vue. That
 * divergence was also the last residual noise in the cross-binding render
 * fingerprints, since the badge contributes an `<svg>` and the tooltip
 * contributes text to an otherwise textless element. The rule and the styling
 * therefore both live here, so the five bindings cannot drift apart again: a
 * binding supplies only the markup, never the decision or the look.
 *
 * @module render/element-action-affordance
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** Class on the element box that hosts a link tooltip (drives `:hover`). */
export declare const LINK_TOOLTIP_HOST_CLASS = "pptx-link-host";
/** Class on the tooltip's outer positioning box. */
export declare const LINK_TOOLTIP_CLASS = "pptx-link-tooltip";
/** Class on the tooltip's bordered panel. */
export declare const LINK_TOOLTIP_PANEL_CLASS = "pptx-link-tooltip-panel";
/** Class on the tooltip's destination line. */
export declare const LINK_TOOLTIP_LABEL_CLASS = "pptx-link-tooltip-label";
/** Class on the tooltip's "how to follow this" hint line. */
export declare const LINK_TOOLTIP_HINT_CLASS = "pptx-link-tooltip-hint";
/** Class on the amber action badge. */
export declare const ACTION_INDICATOR_CLASS = "pptx-action-indicator";
/**
 * `d` of the lightning bolt inside the badge, on a `0 0 24 24` viewBox.
 *
 * Shared rather than restated per binding so the glyph cannot drift; it is the
 * same path React has drawn since the badge was introduced.
 */
export declare const ACTION_INDICATOR_ICON_PATH = "M13 2L3 14h9l-1 8 10-12h-9l1-8z";
/**
 * Styling for both affordances, injected once per document by each binding.
 *
 * Written as plain CSS against the `--pptx-*` theme tokens (rather than as
 * Tailwind utilities, which only React and Vue can use) so Angular, Vanilla and
 * Svelte get the identical look for free, and so a theme override reaches all
 * five.
 *
 * `font-family` is stated explicitly and deliberately. Left to inherit, the
 * tooltip picks up whatever the host app happens to set, which is how React and
 * Vue ended up rendering the same tooltip in two different stacks and put 80
 * spurious entries into the render-parity fingerprints. Pinning it here makes
 * the affordance's typography a property of the affordance.
 */
export declare const ACTION_AFFORDANCE_CSS = "\n[data-pptx-read-only] .pptx-action-indicator,\n[data-pptx-read-only] .pptx-link-tooltip {\n\tdisplay: none;\n}\n.pptx-action-indicator {\n\tposition: absolute;\n\ttop: -4px;\n\tright: -4px;\n\tz-index: 20;\n\tdisplay: flex;\n\twidth: 16px;\n\theight: 16px;\n\talign-items: center;\n\tjustify-content: center;\n\tborder-radius: 9999px;\n\tbackground: #f59e0b;\n\t/* Left pointer-interactive on purpose: the badge's native title attribute is\n\t   the only place the deck's screen tip is readable, and a title on a\n\t   pointer-transparent node never fires. Clicks still reach the element\n\t   underneath by bubbling, so nothing is swallowed. */\n\tbox-shadow: 0 1px 3px 0 rgb(0 0 0 / 10%), 0 1px 2px -1px rgb(0 0 0 / 10%);\n}\n.pptx-action-indicator svg {\n\twidth: 10px;\n\theight: 10px;\n\tcolor: #fff;\n}\n.pptx-link-tooltip {\n\tposition: absolute;\n\ttop: 100%;\n\tleft: 4px;\n\tz-index: 9999;\n\tmax-width: 16rem;\n\tmargin-top: 4px;\n\topacity: 0;\n\ttransition: opacity 150ms;\n\tpointer-events: none;\n\tfont-family: system-ui, -apple-system, 'Segoe UI', Roboto, sans-serif;\n\ttext-align: left;\n}\n.pptx-link-host:hover > .pptx-link-tooltip {\n\topacity: 1;\n}\n.pptx-link-tooltip-panel {\n\tborder: 1px solid var(--pptx-border, #374151);\n\tborder-radius: 0.25rem;\n\tbackground: var(--pptx-popover, #111827);\n\tpadding: 6px 10px;\n\tbox-shadow: 0 10px 15px -3px rgb(0 0 0 / 10%), 0 4px 6px -4px rgb(0 0 0 / 10%);\n}\n.pptx-link-tooltip-label {\n\toverflow: hidden;\n\tcolor: var(--pptx-foreground, #f3f4f6);\n\tfont-size: 12px;\n\tfont-weight: 400;\n\tfont-style: normal;\n\tline-height: 16px;\n\tletter-spacing: normal;\n\ttext-decoration: none;\n\ttext-overflow: ellipsis;\n\ttext-transform: none;\n\twhite-space: nowrap;\n}\n.pptx-link-tooltip-hint {\n\tmargin-top: 2px;\n\tcolor: var(--pptx-muted-foreground, #9ca3af);\n\tfont-size: 10px;\n\tfont-weight: 400;\n\tfont-style: normal;\n\tline-height: 12px;\n\tletter-spacing: normal;\n\ttext-decoration: none;\n\ttext-transform: none;\n}\n";
/**
 * Inject {@link ACTION_AFFORDANCE_CSS} into a document exactly once.
 *
 * Every binding calls this from its viewer root rather than shipping the rules
 * in its own stylesheet, because a per-package copy is precisely how the two
 * existing implementations drifted. Idempotent, and a no-op under SSR.
 */
export declare function ensureActionAffordanceStyles(doc?: Document): void;
/** Translated strings the affordances fall back to when the deck names none. */
export interface ActionAffordanceLabels {
    /** Badge title when neither action carries a screen tip ("Has action"). */
    hasAction: string;
    /** Tooltip label when the action names no destination ("Link"). */
    link: string;
    /** Hint for an action that opens a URL ("Ctrl+Click to follow link"). */
    followLink: string;
    /** Hint for a navigation/verb action ("Active in presentation mode"). */
    presentationMode: string;
}
/**
 * Build the label set from a binding's translator.
 *
 * The four dictionary keys are named once, here, so a binding cannot quietly
 * hard-code English (which is how React's badge shipped an untranslated "Has
 * action" while the key for it already existed).
 */
export declare function actionAffordanceLabels(translate: (key: string) => string): ActionAffordanceLabels;
/** Where the affordances are being asked for. */
export interface ActionAffordanceContext {
    /**
     * The live editing canvas is showing this element. Thumbnails, presenter
     * previews, export rasters and read-only canvases pass `false`.
     */
    canInteract: boolean;
    /** This stage is a running slide show; a hard veto (see the module note). */
    presenting?: boolean;
    labels: ActionAffordanceLabels;
}
/** What a binding should render for one element. */
export interface ElementActionAffordance {
    /** Draw the amber badge. */
    showIndicator: boolean;
    /** `title` for the badge: the deck's screen tip, else the generic label. */
    indicatorTitle: string;
    /** Draw the hover tooltip (and put {@link LINK_TOOLTIP_HOST_CLASS} on the box). */
    showLinkTooltip: boolean;
    /** Destination line: screen tip, else URL, else the `ppaction://` verb. */
    linkTooltipLabel: string;
    /** Hint line, already resolved to the URL / navigation wording. */
    linkTooltipHint: string;
}
/**
 * Decide which action affordances an element gets, and with what text.
 *
 * Kept a single call returning both affordances (rather than two predicates)
 * because they share the same gate and the same fallback chain, and the one
 * time they were derived separately per binding they immediately diverged.
 */
export declare function resolveElementActionAffordance(element: PptxElement, context: ActionAffordanceContext): ElementActionAffordance;
//# sourceMappingURL=element-action-affordance.d.ts.map