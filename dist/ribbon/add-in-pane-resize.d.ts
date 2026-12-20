export declare class AddInPaneWidth {
    #private;
    private readonly host;
    private readonly update;
    value: number;
    min: number;
    max: number;
    constructor(host: HTMLElement, update: () => void);
    layout(): void;
    private resize;
    private direction;
    key: (event: KeyboardEvent) => void;
    press: (event: PointerEvent) => void;
    move: (event: PointerEvent) => void;
    release: () => void;
}
