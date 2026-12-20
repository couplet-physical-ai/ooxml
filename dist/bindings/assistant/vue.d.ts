import { type MaybeRefOrGetter, type ShallowRef } from 'vue';
import { type EditorAssistantOptions } from './editor-assistant.js';
import type { AssistantBridge, AssistantCommands, AssistantFormat, AssistantState } from './types.js';
/**
 * The assistant of the editor behind a template ref: a readonly `state` ref (`pending`, `mode`...)
 * with `describe`, `call`, `approve` and `reject`. Pass the options as a ref or getter to change
 * them live. The end of the calling scope rejects what is pending.
 */
export declare function useEditorAssistant(format: AssistantFormat, target: MaybeRefOrGetter<unknown>, options?: MaybeRefOrGetter<EditorAssistantOptions>): AssistantCommands & {
    readonly state: Readonly<ShallowRef<AssistantState>>;
    readonly bridge: AssistantBridge;
};
/** The state of a shared bridge, for a chat panel that holds no editor itself. */
export declare function useAssistantBridge(bridge: AssistantBridge): Readonly<ShallowRef<AssistantState>>;
