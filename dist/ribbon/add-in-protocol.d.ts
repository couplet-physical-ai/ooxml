import type { OfficeAddInHost } from 'ooxml-core/automation/add-ins';
import type { OfficeAddInSelection } from './add-in-runtime-settings.js';
export declare const ADD_IN_PROTOCOL = "ooxml-office-add-in:1";
export declare const ADD_IN_TEXT_LIMIT = 32768;
export declare const ADD_IN_TIMEOUT = 10000;
export declare const HOST_NAMES: {
    readonly word: 'Word';
    readonly excel: 'Excel';
    readonly powerpoint: 'PowerPoint';
};
export type OfficeHostName = (typeof HOST_NAMES)[OfficeAddInHost];
export interface BridgeRequest {
    id: number;
    method: string;
    value?: string;
}
export type BridgeResult = {
    value: string | null;
} | {
    error: string;
};
export declare function bridgeRequest(value: unknown): BridgeRequest | undefined;
export declare function dispatchAddInRequest(request: BridgeRequest, permissions: readonly string[], selection: OfficeAddInSelection | undefined): BridgeResult;
export declare function isPaneHandshake(event: MessageEvent, source: Window | null): boolean;
