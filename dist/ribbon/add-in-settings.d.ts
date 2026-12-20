import type { AddInDialogHost } from './add-in-dialog.js';
/** Trusted host commands for add-ins that are already implemented by the host. */
export interface OfficeAddInCatalogEntry {
    id: string;
    label: string;
    install: () => void | Promise<void>;
    remove?: () => void | Promise<void>;
}
/** An opt-in storefront offer. The dialog validates these bytes before asking for consent. */
export interface OfficeAddInOffer {
    id: string;
    label: string;
    read(signal: AbortSignal): File | Promise<File>;
}
export type OfficeAddInStorefront = 'off' | {
    kind: 'microsoft';
    url?: string;
    label?: string;
} | {
    kind: 'catalog';
    entries: readonly OfficeAddInOffer[];
};
/** The callback receives only a normalized Marketplace asset ID. */
export type OfficeAddInMarketplaceResolver = (assetId: string, signal: AbortSignal) => Promise<Uint8Array | ArrayBuffer>;
/** Set or clear the trusted catalog for a single editor or host container. */
export declare function setOfficeAddInCatalog(host: AddInDialogHost, entries: readonly OfficeAddInCatalogEntry[]): void;
/** Enable or disable a storefront for one editor or host container. The default is off. */
export declare function setOfficeAddInStorefront(host: AddInDialogHost, storefront: OfficeAddInStorefront): void;
/** Register a resolver, or pass null to turn resolution off inside this scope. */
export declare function setOfficeAddInMarketplaceResolver(host: AddInDialogHost, resolver: OfficeAddInMarketplaceResolver | null): void;
export declare function addInSettings(scopes: readonly AddInDialogHost[]): {
    catalog: readonly OfficeAddInCatalogEntry[];
    storefront: OfficeAddInStorefront;
    resolver: OfficeAddInMarketplaceResolver | null | undefined;
};
