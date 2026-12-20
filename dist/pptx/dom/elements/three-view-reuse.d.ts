import type { PptxThreeViewElement, ThreeViewSpec } from '../../index.js';
/** The live views under `root`, keyed by their spec. */
export declare function collectThreeViews(root: ParentNode): Map<ThreeViewSpec, PptxThreeViewElement>;
/** Run `render` with `views` available to {@link takeReusableThreeView}. */
export declare function withReusableThreeViews<T>(views: Map<ThreeViewSpec, PptxThreeViewElement>, render: () => T): T;
/** Take (once) the outgoing stage's view for `spec`, if there is one. */
export declare function takeReusableThreeView(spec: ThreeViewSpec): PptxThreeViewElement | null;
//# sourceMappingURL=three-view-reuse.d.ts.map