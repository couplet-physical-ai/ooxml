import type { CloudFileProvider } from 'ooxml-core/embedding';
import { type VisioLocale } from './ribbon-locale.js';
/**
 * The Account page's "Connected services" list when the host passes `fileProviders`: the shared
 * `<office-ui-connected-services>` already on the page, handed the same providers File > Open
 * uses. Without providers it renders nothing.
 */
export declare class ConnectedServices {
    #private;
    constructor(root: ParentNode);
    setProviders(providers: readonly CloudFileProvider[]): void;
    setLocale(locale: VisioLocale): void;
}
