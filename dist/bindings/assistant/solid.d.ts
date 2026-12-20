import { type Accessor } from 'solid-js';
import { type EditorAssistantOptions } from './editor-assistant.js';
import type { AssistantBridge, AssistantCommands, AssistantFormat, AssistantState } from './types.js';
/**
 * The assistant of the editor whose handle `target()` holds: a `state` accessor (`pending`,
 * `mode`...) with `describe`, `call`, `approve` and `reject`. `options` is an accessor, so it may
 * read signals. Disposing the calling component rejects what is pending.
 */
export declare function createEditorAssistant(format: AssistantFormat, target: Accessor<unknown>, options?: Accessor<EditorAssistantOptions>): AssistantCommands & {
    readonly state: Accessor<AssistantState>;
    readonly bridge: AssistantBridge;
};
/** The state of a shared bridge, for a chat panel that holds no editor itself. */
export declare function createAssistantBridgeState(bridge: AssistantBridge): Accessor<AssistantState>;
