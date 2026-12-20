export declare function drawRulerFor(root: HTMLElement): {
    readonly visible: boolean;
    readonly angle: number;
    setLabels(name: string, instructions: string): void;
    set(nextVisible: boolean, degrees: number): void;
    subscribe(listener: () => void): () => void;
};
//# sourceMappingURL=draw-ruler.d.ts.map