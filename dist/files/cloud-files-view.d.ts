import type { CloudAccount, CloudEntry, CloudFileProvider } from 'ooxml-core/embedding';
import { type OfficeCloudFilesLabels } from './cloud-files-labels.js';
export type CloudFilesView = 'recent' | 'files' | 'search';
export interface CloudFilesCrumb {
    readonly id: string | undefined;
    readonly name: string;
}
/** What `<office-ui-cloud-files>` renders from: its state plus the actions the template calls. */
export interface CloudFilesViewModel {
    readonly text: OfficeCloudFilesLabels;
    readonly providers: readonly CloudFileProvider[];
    readonly locale: string | undefined;
    readonly view: CloudFilesView;
    readonly path: readonly CloudFilesCrumb[];
    readonly entries: readonly CloudEntry[];
    readonly next: string | undefined;
    readonly loading: boolean;
    readonly error: string;
    readonly query: string;
    readonly opening: string | undefined;
    readonly progress: {
        loaded: number;
        total?: number;
    } | undefined;
    readonly focusIndex: number;
    accepted(entry: CloudEntry): boolean;
    select(index: number, entry: CloudEntry): void;
    show(view: CloudFilesView): void;
    enter(crumbIndex: number): void;
    loadMore(): void;
    choose(providerId: string): void;
    signIn(): void;
    signOut(): void;
    search(event: Event): void;
    openLink(event: Event): void;
    cancel(): void;
    keydown(event: KeyboardEvent): void;
}
/** The signed-out state: the provider's name, an explanation and the host's Sign in. */
export declare function renderSignedOut(vm: CloudFilesViewModel, provider: CloudFileProvider): import("lit").TemplateResult<1>;
/** The signed-in browser: toolbar, optional link field, breadcrumb, listing and open status. */
export declare function renderBrowser(vm: CloudFilesViewModel, provider: CloudFileProvider, account: CloudAccount): import("lit").TemplateResult<1>;
