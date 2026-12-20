import { type MaybeRefOrGetter, type ShallowRef } from 'vue';
import type { FollowController } from './index.js';
export declare function useFollow<S>(controller: FollowController<S>, target: MaybeRefOrGetter<unknown>): Readonly<ShallowRef<S>>;
