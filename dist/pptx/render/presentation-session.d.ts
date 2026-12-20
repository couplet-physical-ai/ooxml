import type { PresentationSessionMessage, PresentationSnapshot } from './presentation-session-types.js';
export type * from './presentation-session-types.js';
export declare const PRESENTATION_CHANNEL_NAME = "pptx-viewer-presenter";
export declare const PRESENTATION_HASH = "#pptx-audience";
export declare const PRESENTATION_NONCE_KEY = "nonce";
export declare const PRESENTATION_MESSAGE_ORIGIN = "pptx-viewer-presenter";
export interface AudienceScreenPlacement {
    left: number;
    top: number;
    width: number;
    height: number;
    label?: string;
}
export declare function createPresentationSessionId(): string;
export declare function createInitialPresentationSnapshot(slideIndex?: number): PresentationSnapshot;
export declare function buildPresentationAudienceUrl(source: string, sessionId: string): string;
export declare function parsePresentationSessionId(hash: string): string | null;
export declare function isPresentationAudience(hash: string): boolean;
export declare function isPresentationSessionMessage(value: unknown): value is PresentationSessionMessage;
export declare function resolveAudienceScreenPlacement(sourceWindow?: Window): Promise<AudienceScreenPlacement | null>;
export declare function placeAudienceWindow(target: Window, placement: AudienceScreenPlacement): void;
export declare function swapPresentationWindows(presenter: Window, audience: Window): Promise<boolean>;
export declare function storePresentationDeck(sessionId: string, content: ArrayBuffer | Uint8Array): Promise<void>;
export declare function loadPresentationDeck(sessionId: string): Promise<Uint8Array | null>;
export declare function clearPresentationDeck(sessionId: string): Promise<void>;
//# sourceMappingURL=presentation-session.d.ts.map