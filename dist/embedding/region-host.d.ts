/**
 * Mounts one host region renderer (`HostRegionRenderer` of `ooxml-core/embedding`) into one
 * container and keeps it current. Every product hosts its regions (a File tab page, a dialog
 * body, a pane) through this class, so the mount, update and teardown semantics are identical
 * in Word, Excel, PowerPoint and Visio and in every framework binding; a product only decides
 * WHERE the container goes.
 *
 * `render` remounts only when the renderer itself changes; a new context goes to `update` (a
 * mount function's handle) or the `context` property (a custom element), and only when a field
 * changed. A renderer that throws is caught and logged: it never takes the editor down.
 */
import { type HostRegionRenderer } from 'ooxml-core/embedding';
/** Attribute every region container carries, for host CSS and tests. */
export declare const HOST_REGION_ATTRIBUTE = "data-office-region";
export interface HostRegionHostOptions {
    /** Context fields that are callbacks: never compared, and always call the latest one. */
    callbackKeys?: Iterable<string>;
    /** The attribute the container's region id is written to (`data-office-region`). */
    attribute?: string;
    /** Prefix of the error logged when a renderer throws. */
    label?: string;
}
/** One region container. `C` is the product's region context. */
export declare class HostRegionHost<C extends {
    readonly region: string;
}> {
    #private;
    constructor(container: HTMLElement, options?: HostRegionHostOptions);
    /** The container this host fills. */
    get container(): HTMLElement;
    /** True while a renderer is mounted. */
    get mounted(): boolean;
    /** Mount `renderer`, or deliver a changed `context` to the mounted one. */
    render(renderer: HostRegionRenderer<HTMLElement, C>, latest: C): void;
    /** Tear the renderer down and empty the container. */
    destroy(): void;
}
