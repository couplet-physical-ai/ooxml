import type { FollowController } from '../follow/index.js';
import type { AssistantBridge, AssistantCommands, AssistantFormat, AssistantOptions, AssistantState } from './types.js';
export interface EditorAssistantOptions extends AssistantOptions {
    /** The document's id, which every tool call names. Default the format. */
    readonly id?: string | undefined;
    /**
     * A bridge shared by several editors (`createAssistantBridge()`), so one chat spans them. Its own
     * `configure` then decides `mode`, `policy` and `tools`, not these options.
     */
    readonly bridge?: AssistantBridge | undefined;
}
/**
 * A copy of the options that reads every one of them, the policy's included. Framework hooks call it
 * where reads are tracked, so a change inside a reactive object (`$state`, `createStore`,
 * `reactive`) is followed like a new object, and nothing reads the host's object later.
 */
export declare function readAssistantOptions(options: EditorAssistantOptions): EditorAssistantOptions;
export interface EditorAssistant extends FollowController<AssistantState>, AssistantCommands {
    /** The bridge in use. */
    readonly bridge: AssistantBridge;
    /** Applies new options; another id or bridge moves the editor there. */
    update(options: EditorAssistantOptions): void;
}
export declare function createEditorAssistant(format: AssistantFormat, initial?: EditorAssistantOptions): EditorAssistant;
