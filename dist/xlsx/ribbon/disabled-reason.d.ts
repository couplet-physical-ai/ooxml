import { type Command, type EditorContext } from 'ooxml-core/xlsx/ui';
import type { MenuEntry } from './popover.js';
/** Translated reason for a disabled command (the shared core rule). */
export declare function disabledReason(ctx: EditorContext, command: Command): string | undefined;
export declare function describeDisabled(button: HTMLButtonElement, title: string, reason?: string): void;
export declare function updateMenuAvailability(button: HTMLButtonElement, title: string, entries: MenuEntry[]): void;
