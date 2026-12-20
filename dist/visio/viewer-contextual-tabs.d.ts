import type { VisioShape } from 'ooxml-core/visio';
import type { ViewerState } from './controller.js';
/** The format tabs, in the order the ribbon lists them; one at most shows at a time. */
export declare const CONTEXTUAL_TABS: readonly ['shape-format', 'picture-format', 'container-format', 'chart-design'];
export type ContextualTab = (typeof CONTEXTUAL_TABS)[number];
export type SelectionKind = 'picture' | 'container' | 'chart' | 'shape';
/** The kind of object that decides which specialised tab a single selection gets. */
export declare function selectionKind(shape: VisioShape | undefined): SelectionKind;
/**
 * The one contextual tab for the selection. A lone picture, container or chart gets its own tab
 * (which carries the Arrange and Size controls too) instead of Shape Format; every other
 * selection, including several shapes, gets Shape Format; no selection gets none.
 */
export declare function contextualTabFor(state: ViewerState): ContextualTab | undefined;
/**
 * The state of the contextual tabs. Their Shape Styles, Arrange and Size controls are the Home
 * controls built again: every module that syncs a control by its id updates the first match
 * (Home), so this copies that state onto the contextual twins instead of teaching each module
 * about several copies. Controls that exist only on a contextual tab are synced by their owner.
 */
export declare function renderContextualTabs(toolbar: HTMLElement, state: ViewerState): void;
