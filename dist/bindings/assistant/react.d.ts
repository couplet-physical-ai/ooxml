import { type ReactFollowTarget } from '../follow/react.js';
import { type EditorAssistantOptions } from './editor-assistant.js';
import type { AssistantBridge, AssistantCommands, AssistantFormat, AssistantState } from './types.js';
/**
 * The assistant of the editor behind `ref`: the state (`pending`, `mode`...) with `describe`,
 * `call`, `approve` and `reject`, which keep their identity. Unmounting rejects what is pending.
 */
export declare function useEditorAssistant(format: AssistantFormat, ref: ReactFollowTarget, options?: EditorAssistantOptions): AssistantState & AssistantCommands & {
    readonly bridge: AssistantBridge;
};
/** The state of a shared bridge, for a chat panel that holds no editor itself. */
export declare function useAssistantBridge(bridge: AssistantBridge): AssistantState;
