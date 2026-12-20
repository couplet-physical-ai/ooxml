import type { TeamsClient } from 'ooxml-core/teams';
import type { TeamsHandle } from './handle.js';
import type { OpenFileDetail } from './teams-app.js';
/** The blocks, in the order the app lays them out. */
export declare const TEAMS_BLOCKS: readonly ['channels', 'messages', 'composer', 'prejoin', 'call-controls', 'call'];
export type TeamsBlockKind = (typeof TEAMS_BLOCKS)[number];
/**
 * What the blocks read and act on: a core client (from `createTeams`, your own UI only) or the
 * handle of a mounted Teams binding (the blocks then follow the app on screen and its restarts).
 */
export type TeamsBlockSource = TeamsClient | TeamsHandle;
export interface TeamsBlockOptions {
    /** Display language of the blocks; default English. */
    locale?: string | undefined;
    /** Open an attachment. Default: open its link in a new tab. */
    onOpenFile?: ((detail: OpenFileDetail) => void) | undefined;
    /** New channel was pressed. Default: ask for a name and create it. */
    onCreateChannel?: (() => void) | undefined;
    /** The call's Chat or People button was pressed (the panels are the host's). */
    onCallPanel?: ((panel: 'chat' | 'people') => void) | undefined;
    /** A message's Delete was pressed. Default: confirm in a dialog, then delete. */
    onDeleteMessage?: ((messageId: string) => void) | undefined;
}
/** Renders one block into `host` for the given state; `nothing` without a client. */
export declare function renderTeamsBlock(host: HTMLElement, kind: TeamsBlockKind, source: TeamsBlockSource | null, options?: TeamsBlockOptions): void;
