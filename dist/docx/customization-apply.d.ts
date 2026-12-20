/**
 * Applies `<docx-editor>`'s `customization` property: the capabilities reach the ribbon (through
 * `hiddenActions`), the read-only state (a lock beside the host's switch and a viewer role), the
 * File tab, the title bar, the context menu and the shortcuts, which all read the resolved object
 * from `core.viewOptions.customization`.
 */
import type { EditorCore } from './editor-core.js';
import { type WordCustomization, type WordRegionContext } from './customization.js';
/** Replaces the customisation (an equal object identity is a no-op) and re-applies it. */
export declare function setWordCustomization(core: EditorCore, value: WordCustomization | null): void;
/** The context of a host region of `<docx-editor>` (a File tab page). */
export declare function wordRegionContext(core: EditorCore, region: string): WordRegionContext;
