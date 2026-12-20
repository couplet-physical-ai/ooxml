/**
 * Structural state of the editor chrome, written as attributes so the shared sheet needs no
 * `:has()`.
 *
 * The bindings wrap the task panes, the inspector and the stage in different elements, and the
 * sheet used `:has()` to find those wrappers. Chrome re-matches a `:has()` rule on every DOM
 * change below the element it is anchored on, and the slide stage lives below the chrome body,
 * so each slide switch restyled the whole editor about ten times. One observer per editor now
 * names the wrappers instead (`data-pptx-body-slot`, `data-pptx-task-pane` and friends) and the
 * sheet selects on those attributes, which a DOM change below them does not invalidate.
 *
 * Every binding mounts the observer next to its copy of the chrome sheet (`EditorChromeStyle`).
 */
/** The contextual tabs whose Arrange group holds the binding's arrange controls. */
export declare const COMPACT_ARRANGE_GROUPS: string;
/** On each direct child of the chrome body: what it is or holds (space-separated tokens). */
export declare const BODY_SLOT_ATTRIBUTE = "data-pptx-body-slot";
/** On the chrome body: which task panes it holds (`open`, `selection`, `add-in`). */
export declare const TASK_PANE_ATTRIBUTE = "data-pptx-task-pane";
/** On an element inside the body whose direct child is the slide viewport. */
export declare const VIEWPORT_HOST_ATTRIBUTE = "data-pptx-viewport-host";
/** On the ribbon while an add-in's own tab is selected. */
export declare const MANIFEST_TAB_ATTRIBUTE = "data-pptx-manifest-tab-active";
/** On a ribbon content row that holds the Home tab's Font group. */
export declare const HOME_RIBBON_ATTRIBUTE = "data-pptx-ribbon-home";
/** On the `div` that directly wraps a binding's arrange controls. */
export declare const ARRANGE_HOST_ATTRIBUTE = "data-pptx-arrange-host";
/**
 * On a contextual Arrange group: its small commands stack three to a column (the shared ribbon
 * group's `data-stack-small`). Every binding nests the controls differently, so the attribute
 * goes on the group, whose row is the one grid all of them flatten into.
 */
export declare const STACK_SMALL_ATTRIBUTE = "data-stack-small";
/**
 * Keep the chrome state attributes of the editor around `anchor` (the binding's chrome style
 * element, or the editor root itself) current until the returned function is called.
 *
 * Attributes are written in a mutation observer callback, which runs before the next style
 * recalc, so a pane that opens never paints a frame with the old layout.
 */
export declare function observeEditorChromeState(anchor: Element): () => void;
//# sourceMappingURL=chrome-state.d.ts.map