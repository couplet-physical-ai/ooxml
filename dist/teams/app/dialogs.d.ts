import { type MessageDialogHost } from '../../dialog/message-dialogs.js';
import type { TeamsTranslate } from '../i18n/translator.js';
/** In-app replacements for the browser's confirm and prompt, worded by the Teams dictionary. */
export interface TeamsDialogContext {
    t: TeamsTranslate;
    /** Where the dialog mounts so it inherits the app's tokens (the app or an element inside it). */
    host?: MessageDialogHost;
}
/**
 * Ask a yes/no question. `confirmKey` names the confirm button (OK by default); `danger` styles it
 * as destructive and focuses Cancel first.
 */
export declare function confirmTeams({ t, host }: TeamsDialogContext, message: string, options?: {
    confirmKey?: 'common.ok' | 'common.discard' | 'chat.delete';
    danger?: boolean;
}): Promise<boolean>;
/** Ask for a name; resolves the trimmed text, or null when cancelled or left empty. */
export declare function promptTeamsName({ t, host }: TeamsDialogContext, message: string, defaultValue: string): Promise<string | null>;
