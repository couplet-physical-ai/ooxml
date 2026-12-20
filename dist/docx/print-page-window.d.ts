/** Fixed-size page shells keep scroll geometry stable while only nearby content is mounted. */
export declare class PrintPageWindow {
    private readonly root;
    private virtual;
    private pages;
    private mounted;
    private revision;
    constructor(root: HTMLElement, virtual: boolean);
    add(sheet: HTMLElement, draw: () => () => void): void;
    sheet(index: number): HTMLElement | undefined;
    update(index: number, draw: () => () => void): void;
    resize(count: number, virtual: boolean): void;
    mount(index: number): void;
    private unmount;
    private changed;
    /** Mounts the pages around `center`; `pinned` pages stay mounted wherever the window is. */
    show(center: number, pinned?: number | readonly (number | undefined)[]): void;
    all(): void;
    snapshot(index: number): HTMLElement | undefined;
}
