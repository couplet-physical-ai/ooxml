/**
 * Host File tab pages (`backstage.extraPages`) in the shared `<office-ui-backstage>`: the nav
 * entries go after the built-in pages of their group, and each page body is a host region
 * (`backstage.host.<id>`) mounted through `HostRegionHost` the first time it is shown. A shown
 * page stays mounted (the File view hides it) until the host removes it, replaces its renderer
 * or the editor is destroyed. Word, Excel and Visio share this; PowerPoint renders its own nav.
 */
import { type HostBackstagePage, type HostBackstageRegionId, type HostRegionRenderer } from 'ooxml-core/embedding';
import type { OfficeBackstageItem } from '../chrome/backstage.js';
export interface HostBackstagePagesOptions<C> {
    /** The context of a page's region, read every time the page is shown or refreshed. */
    context(region: HostBackstageRegionId, page: HostBackstagePage<HostRegionRenderer<HTMLElement, C>>): C;
    /** Class of each page container, for products that style their File view pages. */
    pageClass?: string;
    /** Prefix of the error logged when a renderer throws. */
    label?: string;
}
export interface HostBackstagePages<C> {
    /** The nav items with the host pages placed after the built-in pages of their group. */
    items(builtIn: readonly OfficeBackstageItem[]): OfficeBackstageItem[];
    /** Replace the host pages: containers of removed pages are torn down and removed. */
    setPages(pages: readonly HostBackstagePage<HostRegionRenderer<HTMLElement, C>>[] | undefined): void;
    /** True when `itemId` is a host page; mounts it (or delivers a new context) when it is. */
    show(itemId: string): boolean;
    /** Deliver a fresh context to every mounted page (after a locale or edit-state change). */
    refresh(): void;
    /** Tear every page down and remove its container. */
    destroy(): void;
}
/** Manages the host pages of one File view (`backstage`, an `<office-ui-backstage>`). */
export declare function createHostBackstagePages<C extends {
    readonly region: string;
}>(backstage: HTMLElement, options: HostBackstagePagesOptions<C>): HostBackstagePages<C>;
