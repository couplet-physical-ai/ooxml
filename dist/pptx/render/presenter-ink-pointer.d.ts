import type { PresenterInkInputDeps } from './presenter-ink-mirror.js';
/**
 * What the handlers read from a pointer event: a DOM `PointerEvent` and a
 * framework's synthetic pointer event both fit.
 */
export interface PresenterInkPointerEvent {
    readonly clientX: number;
    readonly clientY: number;
    /** The `buttons` mask (1 = primary held). */
    readonly buttons: number;
    readonly pointerId: number;
    /** The slide box the handler is bound to. */
    readonly currentTarget: EventTarget | null;
}
/** Pointer handlers for the slide box; cancel ends a stroke as up does. */
export interface PresenterInkPointerHandlers {
    onPointerDown(event: PresenterInkPointerEvent): void;
    onPointerMove(event: PresenterInkPointerEvent): void;
    onPointerUp(): void;
    onPointerCancel(): void;
}
/**
 * Pointer handlers that draw with the armed tool into the presenter session
 * snapshot (shared {@link createPresenterInkInput}), measured against the
 * element they are bound to.
 */
export declare function createPresenterInkPointerHandlers(deps: PresenterInkInputDeps): PresenterInkPointerHandlers;
//# sourceMappingURL=presenter-ink-pointer.d.ts.map