import type { EditorView } from 'prosemirror-view';
import { PresenceClient, type PresenceConfig, type PresenceMessage, type PresenceReceiveResult } from './presence.js';
export declare class EditorPresence {
    private element;
    private view;
    readonly client: PresenceClient;
    private profile?;
    private scheduled;
    constructor(config: PresenceConfig, element: HTMLElement, view: () => EditorView | undefined);
    publish(profile: {
        name: string;
        color: string;
    }): PresenceMessage | null;
    receive(input: unknown): PresenceReceiveResult['status'];
    leave(): PresenceMessage | null;
    /** Re-renders peer labels after a display-locale change. */
    relocalize(): void;
    schedule(): void;
    private emit;
}
