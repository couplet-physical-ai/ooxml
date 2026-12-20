import type { CloudFileProvider, CloudOpenedFile } from 'ooxml-core/embedding';
import { type VisioLocale } from './ribbon-locale.js';
/**
 * The places of File > Open when the host passes `fileProviders`: the shared
 * `<office-ui-open-places>` already on the page wraps This device (the Browse tile) and shows
 * the cloud file browser for `.vsdx` drawings per provider. Without providers it shows only
 * the Browse tile.
 */
export declare class CloudPlaces {
    #private;
    private readonly onOpen;
    constructor(section: HTMLElement, onOpen: (file: CloudOpenedFile, providerId: string) => void, signal: AbortSignal);
    get providers(): readonly CloudFileProvider[];
    setProviders(providers: readonly CloudFileProvider[] | null | undefined): void;
    setLocale(locale: VisioLocale): void;
}
