import type { EditorCore } from './editor-core.js';
type DrawTab = typeof import('./draw-tab.js');
/** The Draw tab's module once it has loaded. */
export declare const drawTab: () => DrawTab | undefined;
/** Loads the Draw tab, builds its panel in `core`'s ribbon and refreshes the editor's controls. */
export declare function loadDrawTab(core: EditorCore): Promise<DrawTab>;
export {};
