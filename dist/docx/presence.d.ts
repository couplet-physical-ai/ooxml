import { DecorationSet } from 'prosemirror-view';
import { Plugin, type EditorState, type Transaction } from 'prosemirror-state';
import type { EditorLocale } from './localization.js';
export declare const PRESENCE_PALETTE: readonly ['#2563eb', '#c2410c', '#15803d', '#a21caf', '#0e7490', '#b91c1c', '#4f46e5', '#a16207'];
export declare function validatePresenceProfile(profile: {
    name: string;
    color: string;
}): {
    name: string;
    color: string;
};
export interface PresenceConfig {
    sessionId: string;
    clientId: string;
    /** Display locale of peer labels; English when omitted. */
    locale?: () => EditorLocale;
}
export interface PresenceMessage {
    protocol: 1;
    sessionId: string;
    clientId: string;
    kind: 'selection' | 'leave';
    sequence: number;
    version: number;
    name?: string;
    color?: string;
    anchor?: number;
    head?: number;
}
export type PresenceReceiveResult = {
    status: 'applied';
    transaction: Transaction;
} | {
    status: 'duplicate' | 'stale' | 'out-of-order' | 'wrong-session' | 'invalid';
    reason?: string;
};
export interface PeerPresence {
    clientId: string;
    name: string;
    color: (typeof PRESENCE_PALETTE)[number];
    anchor: number;
    head: number;
    fingerprint: string;
    sequence: number;
}
/** A no-op transaction that makes the presence plugin recompute its localized labels. */
export declare function refreshPresenceLabels(state: EditorState): Transaction;
export declare function getPresenceDecorations(state: EditorState, locale?: EditorLocale): DecorationSet;
/** Transient selection sharing for a host-provided transport; it does not send data itself. */
export declare class PresenceClient {
    readonly plugin: Plugin;
    readonly sessionId: string;
    readonly clientId: string;
    private readonly received;
    private sequence;
    constructor(config: PresenceConfig);
    publish(state: EditorState, profile: {
        name: string;
        color: string;
    }): PresenceMessage | null;
    leave(state: EditorState): PresenceMessage;
    receive(state: EditorState, input: unknown): PresenceReceiveResult;
}
