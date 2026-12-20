import type { LiveEditorElement } from 'ooxml-core/automation';
import type { TeamsClient } from 'ooxml-core/teams';
import type { AssistantFormat, AssistantOptions, AssistantToolCall, AssistantToolDescriptor, AssistantToolResult, PendingEdit } from './types.js';
export interface BridgeHostOptions {
    tools(): AssistantOptions['tools'];
    allowEdits(): boolean;
    review(proposal: Omit<PendingEdit, 'id' | 'format'>): boolean | Promise<boolean>;
}
export interface BridgeHosts {
    addDocument(id: string, format: Exclude<AssistantFormat, 'teams'>, element: LiveEditorElement): () => void;
    addTeams(id: string, client: () => TeamsClient | null | undefined): () => void;
    /** The tools for editors of these formats; loads nothing when there are none. */
    describe(formats: ReadonlySet<AssistantFormat>): Promise<AssistantToolDescriptor[]>;
    call(teams: boolean, name: string, call: AssistantToolCall): Promise<AssistantToolResult>;
}
export declare function createBridgeHosts(options: BridgeHostOptions): BridgeHosts;
