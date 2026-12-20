import type { FormatDialogKind, FormatDialogs } from './format-dialogs.js';
/** Opens `kind` and waits for the module it loads on first open, so its fields can be read. */
export declare function openLoaded(dialogs: FormatDialogs, kind: FormatDialogKind, opener?: HTMLElement): Promise<void>;
