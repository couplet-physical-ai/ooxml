/** Display capture stays local and starts only inside a user gesture. */
export declare function canCaptureDisplay(): boolean;
export declare function openDisplayCapture(audio: boolean, signal?: AbortSignal, pointer?: boolean): Promise<MediaStream | undefined>;
export declare function stopDisplayCapture(stream: MediaStream): void;
export declare function captureDisplayFrame(doc: Document): Promise<HTMLCanvasElement | undefined>;
export declare function previewDisplay(doc: Document, stream: MediaStream): Promise<{
    image: HTMLCanvasElement;
    video: HTMLVideoElement;
    release: () => void;
}>;
export interface CapturedDisplayRecording {
    readonly recorder: MediaRecorder;
    readonly result: Promise<Blob | undefined>;
    cancel(): void;
}
export declare function startDisplayRecording(stream: MediaStream, source?: MediaStream, release?: () => void): CapturedDisplayRecording;
