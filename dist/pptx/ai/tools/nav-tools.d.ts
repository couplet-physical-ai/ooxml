/**
 * Navigation tool executors: move the viewport and drive selection. These are
 * view-state changes (not document edits), so they act on the bridge directly
 * and never stage a proposal.
 */
import type { AiToolExecutor } from './executor-base.js';
/** Navigation executors keyed by tool name. */
export declare const navExecutors: {
    go_to_slide: AiToolExecutor;
    select_elements: AiToolExecutor;
};
//# sourceMappingURL=nav-tools.d.ts.map