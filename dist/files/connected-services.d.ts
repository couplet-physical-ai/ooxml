import { nothing } from 'lit';
import type { CloudFileProvider } from 'ooxml-core/embedding';
import { OfficeElement } from '../base.js';
/** Every user-visible string of `<office-ui-connected-services>`; set `labels` (partial). */
export interface OfficeConnectedServicesLabels {
    heading: string;
    /** Shown under the heading. */
    description: string;
    /** A provider with no account; `{provider}` is its label. */
    notConnected: string;
    connect: string;
    disconnect: string;
    /** A connected provider whose host gives no sign-out (the host manages the session). */
    managed: string;
    /** A failed connect or disconnect; `{provider}` is its label. */
    failed: string;
}
export declare const DEFAULT_CONNECTED_SERVICES_LABELS: OfficeConnectedServicesLabels;
export type OfficeConnectedServiceChangeEvent = CustomEvent<{
    providerId: string;
    connected: boolean;
}>;
/**
 * `<office-ui-connected-services>`: the Account page's list of linked storage, the same in every
 * product and the Office app. One row per `CloudFileProvider` with its account (name and email)
 * and Connect or Disconnect, which call the provider's own `signIn` and `signOut`: the host's
 * sign-in, never one of the element's. A provider without `signOut` shows that its session is
 * managed by the host. It follows `subscribe`, so signing in from File > Open updates it too.
 * Properties: `providers`, `labels` (see `DEFAULT_CONNECTED_SERVICES_LABELS`), `heading-level`.
 * Event: `office-connected-service-change` `{ providerId, connected }` after a change made here.
 * Without providers it renders nothing.
 */
export declare class OfficeUiConnectedServices extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        providers: {
            attribute: boolean;
        };
        labels: {
            attribute: boolean;
        };
        headingLevel: {
            type: NumberConstructor;
            attribute: string;
        };
        busy: {
            state: boolean;
        };
        failed: {
            state: boolean;
        };
    };
    providers: readonly CloudFileProvider[];
    labels: Partial<OfficeConnectedServicesLabels>;
    headingLevel: number;
    busy: string | null;
    failed: string | null;
    private subscriptions;
    constructor();
    connectedCallback(): void;
    disconnectedCallback(): void;
    protected willUpdate(changed: Map<PropertyKey, unknown>): void;
    private label;
    private subscribe;
    private unsubscribe;
    private toggle;
    private row;
    protected render(): typeof nothing | import("lit").TemplateResult<1>;
}
export declare const defineConnectedServices: import("../index.js").Definer;
