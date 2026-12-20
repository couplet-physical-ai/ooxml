import type { CloudFileKind, CloudFileProvider } from 'ooxml-core/embedding';
import { OfficeElement } from '../base.js';
import type { OfficeCloudFilesLabels } from './cloud-files-labels.js';
/** The labels of the place switcher; the browser's own labels pass through `labels` too. */
export interface OfficeOpenPlacesLabels extends OfficeCloudFilesLabels {
    /** The tab of the product's own device content (Browse, recent files). */
    thisDevice: string;
    /** Accessible name of the place switcher. */
    places: string;
}
export declare const DEFAULT_OPEN_PLACES_LABELS: Pick<OfficeOpenPlacesLabels, 'thisDevice' | 'places'>;
/** The id of the device place; every other place id is a provider id. */
export declare const DEVICE_PLACE = "device";
export type OfficeOpenPlaceChangeEvent = CustomEvent<{
    place: string;
}>;
/**
 * `<office-ui-open-places>`: the places of File > Open, the same in every product. A tab per
 * place: "This device" shows the element's light-DOM children (the product's Browse button and
 * recent list, unchanged), and each `CloudFileProvider` shows `<office-ui-cloud-files>` for it.
 * Without providers it shows only its children, with no tabs. Properties: `providers`, `accept`,
 * `labels` (`thisDevice`, `places` and every cloud browser label), `locale`, `selected` (a place
 * id: `device` or a provider id). Choosing a tab emits `office-open-place-change` `{ place }`;
 * opening a file bubbles the browser's `office-cloud-file-open` `{ providerId, file }` unchanged.
 */
export declare class OfficeUiOpenPlaces extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        providers: {
            attribute: boolean;
        };
        accept: {
            attribute: boolean;
        };
        labels: {
            attribute: boolean;
        };
        locale: {
            type: StringConstructor;
        };
        selected: {
            type: StringConstructor;
        };
    };
    providers: readonly CloudFileProvider[];
    accept: readonly CloudFileKind[] | undefined;
    labels: Partial<OfficeOpenPlacesLabels>;
    locale: string | undefined;
    selected: string;
    constructor();
    private get places();
    /** The place shown: the chosen one while it still exists, else This device. */
    get place(): string;
    private choose;
    private onKeydown;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineOpenPlaces: import("../index.js").Definer;
