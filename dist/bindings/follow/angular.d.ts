import type { FollowController } from './index.js';
/** The parts of `@angular/core` (19 or later) these helpers use. */
export interface AngularFollow {
    signal<T>(value: T): {
        (): T;
        set(value: T): void;
        asReadonly(): () => T;
    };
    effect(run: () => void): unknown;
    untracked<T>(read: () => T): T;
    inject(token: any): any;
    DestroyRef: unknown;
}
/**
 * Follows `target()` (a `viewChild` signal) and returns the snapshot as a signal. Call it in an
 * injection context (a field initialiser); it ends with the component.
 */
export declare function injectFollow<S>(angular: AngularFollow, controller: FollowController<S>, target: () => unknown): () => S;
