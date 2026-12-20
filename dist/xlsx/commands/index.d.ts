import type { Command } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { commandTabs } from '../ribbon/tabs/index.js';
/** Every UI-COMMANDS command (fresh objects; safe to register on several editors). */
export declare function allCommands(): Command[];
/**
 * Registers the commands, dialogs and ribbon tabs on `ctx`. Returns a disposer for the listeners
 * it adds (the format painter).
 */
export declare function installCommands(ctx: EditorContext): () => void;
export { commandTabs };
