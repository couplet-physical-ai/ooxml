import { type RefObject } from 'react';
import type { FollowController } from './index.js';
/** A component's `ref`, or a handle or element the host already holds. */
export type ReactFollowTarget = RefObject<unknown> | object | null | undefined;
/**
 * Creates the controller once, keeps it on what `target` holds after every commit and returns it
 * with its snapshot. `beforeFollow` runs after each commit, before the target is read.
 */
export declare function useFollow<S, C extends FollowController<S>>(create: () => C, target: ReactFollowTarget, beforeFollow?: (controller: C) => void): {
    controller: C;
    state: S;
};
