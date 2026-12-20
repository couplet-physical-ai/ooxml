import type { SlideInkStroke } from 'ooxml-core/pptx/editor/ink';
export declare function createDrawReplay(stage: HTMLElement, collected: readonly SlideInkStroke[], onUpdate: (time: number, duration: number, playing: boolean) => void): {
    toggle: () => void;
    seek: (value: number) => void;
    dispose(): void;
} | undefined;
//# sourceMappingURL=draw-replay.d.ts.map