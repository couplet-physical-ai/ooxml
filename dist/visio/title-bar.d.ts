import type { OfficeProfile } from '../controls.js';
import type { ViewerState } from './controller.js';
import type { QuickAccessCommand } from './viewer-behaviour.js';
/**
 * Visio's title bar on the shared `office-ui-title-bar`, as Word, Excel and PowerPoint use it: the
 * V mark, the Quick Access Toolbar (Save, Undo, Redo), the drawing's name and state, and the
 * signed-in name at the right. Tell me stays on the ribbon's tab row, where Visio has it.
 */
export declare function createTitleBar(doc: Document): HTMLElement;
export declare function renderTitleBar(bar: HTMLElement, state: ViewerState, fileName: string, profile: OfficeProfile, 
/** Which Quick Access Toolbar commands to show; all of them when omitted. */
shown?: Readonly<Partial<Record<`qat-${QuickAccessCommand}`, boolean>>>, 
/** The progress of a save to host storage; replaces the status while it runs. */
saveLabel?: string): void;
