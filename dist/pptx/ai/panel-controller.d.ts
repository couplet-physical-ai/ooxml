/**
 * The AI panel controller: the assistant's scope (focused targets and a pinned
 * override), pick mode, the composer prefill and the two on-canvas highlight
 * sources that share one overlay.
 *
 *   - PICK MODE: the user clicks the crosshair, then clicks element(s) on the
 *     slide to hand them to the assistant. Each pick is highlighted.
 *   - LIVE TOOL FOCUS: while the assistant runs its tool loop, each tool call
 *     flashes a transient "the AI is working on this" ring on the element the
 *     tool references (see `flashToolTarget`) and opens a short colour-tween
 *     window on the canvas.
 *
 * All five bindings carried a port of this (React and Vue hooks, an Angular
 * store, a Svelte runes class, a vanilla observable) with the same behaviour;
 * it follows the controller convention (`getSnapshot` / `subscribe` / typed
 * actions) in `render/controller`, so each binding only adapts the snapshot to
 * its reactivity. The live selection stays binding state: the controller reads
 * it through `deps` when it pins, and {@link resolveAiEffectiveTargets} derives
 * the effective focus from a snapshot plus the binding's live targets.
 *
 * @module ai/panel-controller
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { PptxController } from '../render/controller/controller.js';
import type { PptxAiFocusedTarget } from './bridge.js';
import type { AiChangeBatch } from './change-animator.js';
import type { AiCanvasHighlight, FocusSelectionInput } from './focus-targets.js';
import type { ToolCanvasTarget } from './tool-target.js';
/** How long a live-tool highlight / colour-tween window stays up after a call. */
export declare const AI_TOOL_FLASH_MS = 2600;
/** One-shot composer prefill; `nonce` bumps on every ask / fix so it re-applies. */
export interface PptxAiPrefill {
    text: string;
    nonce: number;
}
/** The panel controller's state. */
export interface PptxAiPanelState {
    /** The panel is open (bindings that own the open state elsewhere ignore it). */
    readonly isOpen: boolean;
    /** Pinned focus override; null follows the live selection. */
    readonly pinnedFocus: PptxAiFocusedTarget[] | null;
    readonly prefill: PptxAiPrefill;
    /** The user is picking element(s) on the canvas for the assistant. */
    readonly pickMode: boolean;
    /** Elements the user handed to the assistant; they win over a pin. */
    readonly pickTargets: PptxAiFocusedTarget[];
    /** Element rings the canvas draws (picks, then the live tool focus). */
    readonly canvasHighlights: AiCanvasHighlight[];
    /** True while the canvas should tween colour changes (AI is active). */
    readonly canvasAnimating: boolean;
    /** The just-applied change batch the canvas overlay animates. */
    readonly changeBatch: AiChangeBatch | null;
}
/** Live viewer reads the controller needs when it pins the current focus. */
export interface PptxAiPanelControllerDeps {
    /** The live selection (active slide, selected ids). */
    getSelection(): FocusSelectionInput;
    /** The primary selected element, for the "Fix with AI" directive. */
    getSelectedElement?(): PptxElement | null | undefined;
    /** Called whenever an action opens the panel (pick, ask, fix, `open`). */
    onOpen?(): void;
}
/** The AI panel controller (see the module note). */
export interface PptxAiPanelController extends PptxController<PptxAiPanelState> {
    open(): void;
    close(): void;
    toggle(): void;
    /** Focused targets derived from the live selection right now. */
    getLiveTargets(): PptxAiFocusedTarget[];
    /** The assistant's focus right now: picks, else a pin, else the live selection. */
    getEffectiveTargets(): PptxAiFocusedTarget[];
    pinFocus(): void;
    clearPinnedFocus(): void;
    /** Open scoped to the current selection with an empty composer. */
    askAboutSelection(): void;
    /** Open scoped to the current selection with the fix directive for the selected element. */
    fixSelection(): void;
    /** Open scoped to the current selection with the fix directive for `element`. */
    fixElement(element: PptxElement | null | undefined, slideIndex: number): void;
    startPicking(): void;
    /** Leave pick mode, keeping the picks. */
    stopPicking(): void;
    addPick(slideIndex: number, elementId: string): void;
    /** Empty the picks and leave pick mode. */
    clearPicks(): void;
    /**
     * Flash the "AI is working on this" ring for a running tool and open a short
     * colour-tween window. `null` only opens the window (a theme edit, say).
     */
    flashToolTarget(target: ToolCanvasTarget | null): void;
    /** Publish (or clear with `null`) the change batch the canvas animates. */
    showChangeBatch(batch: AiChangeBatch | null): void;
    /** Cancel the pending flash timer (call on teardown). */
    dispose(): void;
}
/** The "Fix with AI" directive for one element (prefilled, never auto-sent). */
export declare function aiFixDirective(element: PptxElement, slideIndex: number): string;
/** The assistant's effective focus: picks win over a pin, which wins over the live selection. */
export declare function resolveAiEffectiveTargets(state: Pick<PptxAiPanelState, 'pinnedFocus' | 'pickTargets'>, liveTargets: PptxAiFocusedTarget[]): PptxAiFocusedTarget[];
/** A pin is the active focus (no picks override it). */
export declare function isAiFocusPinned(state: Pick<PptxAiPanelState, 'pinnedFocus' | 'pickTargets'>): boolean;
/** Build the AI panel controller over the binding's live selection. */
export declare function createPptxAiPanelController(deps: PptxAiPanelControllerDeps): PptxAiPanelController;
//# sourceMappingURL=panel-controller.d.ts.map