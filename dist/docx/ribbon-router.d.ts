import type { EditorCore } from './editor-core.js';
import type { RibbonAction } from './ribbon.js';
/** Routes a ribbon action to the controller that owns it. */
export declare function routeRibbonAction(core: EditorCore, action: RibbonAction, opener?: HTMLElement): void;
