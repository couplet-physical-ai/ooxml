import { type AngularFollow } from '../follow/angular.js';
import { type EditorAssistantOptions } from './editor-assistant.js';
import type { AssistantBridge, AssistantCommands, AssistantFormat, AssistantState } from './types.js';
export { createAssistantBridge } from './bridge.js';
export { createEditorAssistant, readAssistantOptions, type EditorAssistant, type EditorAssistantOptions, } from './editor-assistant.js';
export type * from './types.js';
export type { AiPolicy, AiWriteMode } from 'ooxml-core/ai';
export type { FollowController } from '../follow/index.js';
export type { AngularFollow } from '../follow/angular.js';
/**
 * Angular: the assistant of the editor a `viewChild` signal holds, as a `state` signal with the
 * commands. `options` is read in an effect, so it may read signals. Pass Angular's own functions
 * (`{ signal, effect, untracked, inject, DestroyRef }`) and call it in an injection context.
 */
export declare function injectEditorAssistant(angular: AngularFollow, format: AssistantFormat, target: () => unknown, options?: () => EditorAssistantOptions): AssistantCommands & {
    readonly state: () => AssistantState;
    readonly bridge: AssistantBridge;
};
