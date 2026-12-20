import type { CloudEntry } from 'ooxml-core/embedding';
/** Every user-visible string of `<office-ui-cloud-files>`; set `labels` (partial) to localise. */
export interface OfficeCloudFilesLabels {
    /** Heading of the signed-out state; `{provider}` is the provider label. */
    signInHeading: string;
    signInText: string;
    signIn: string;
    signOut: string;
    /** Name of the provider switcher when more than one provider is given. */
    providers: string;
    recent: string;
    myFiles: string;
    /** Name of the breadcrumb trail. */
    location: string;
    searchPlaceholder: string;
    openLink: string;
    openLinkPlaceholder: string;
    openLinkButton: string;
    files: string;
    name: string;
    modified: string;
    size: string;
    loadMore: string;
    loading: string;
    empty: string;
    emptySearch: string;
    /** Tooltip of a file the host does not accept. */
    unsupported: string;
    /** Status while a file downloads; `{name}` is its name. */
    opening: string;
    /** Status with a percentage; `{name}` and `{percent}`. */
    openingPercent: string;
    cancel: string;
    folder: string;
    failed: string;
}
export declare const DEFAULT_CLOUD_FILES_LABELS: OfficeCloudFilesLabels;
export declare function fillLabel(template: string, values: Record<string, string>): string;
/** The letter in a file's icon: its Office product, nothing for a folder, a dot for anything else. */
export declare function entryBadge(entry: CloudEntry): string;
export declare function formatSize(bytes: number | undefined): string;
export declare function formatModified(modified: number | undefined, locale?: string): string;
export declare function messageOf(error: unknown, fallback: string): string;
