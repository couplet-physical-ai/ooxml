export interface SpeechAlternative {
    readonly transcript: string;
    readonly confidence: number;
}
export interface SpeechResult {
    readonly isFinal: boolean;
    readonly length: number;
    readonly [index: number]: SpeechAlternative;
}
export interface SpeechResultList {
    readonly length: number;
    readonly [index: number]: SpeechResult;
}
export interface SpeechRecognitionEventLite {
    readonly resultIndex: number;
    readonly results: SpeechResultList;
}
export interface SpeechRecognitionLite extends EventTarget {
    continuous: boolean;
    interimResults: boolean;
    lang: string;
    onresult: ((event: SpeechRecognitionEventLite) => void) | null;
    onerror: ((event: Event) => void) | null;
    onend: (() => void) | null;
    start(): void;
    stop(): void;
}
export type SpeechRecognitionCtor = new () => SpeechRecognitionLite;
export type SpeechSupportState = 'unknown' | 'supported' | 'unsupported';
export declare function mergeCaptionResults(resultIndex: number, results: SpeechResultList): string;
export declare function getSpeechRecognitionCtor(): SpeechRecognitionCtor | null;
export declare function captionDisplayText(supportState: SpeechSupportState, captionText: string, fallbackNotSupported: string, fallbackListening: string): string;
//# sourceMappingURL=presentation-subtitles.d.ts.map