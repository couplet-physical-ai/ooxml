import type { FormatDialog } from './font-dialog.js';
export declare function lazyDialog(load: () => Promise<FormatDialog>, failed?: (error: Error) => void): FormatDialog;
