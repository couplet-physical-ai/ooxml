import { type Accessor } from 'solid-js';
import type { FollowController } from './index.js';
export declare function createFollow<S>(controller: FollowController<S>, target: Accessor<unknown>): Accessor<S>;
