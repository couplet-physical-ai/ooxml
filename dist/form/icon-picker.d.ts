export interface PickedOfficeIcon {
    name: string;
    svg: string;
    path: string;
    color: string;
}
interface IconPickerLabels {
    heading?: string;
    search?: string;
    color?: string;
    empty?: string;
    cancel?: string;
    insert?: string;
    close?: string;
    iconName?: (english: string) => string;
}
/** Opens the bundled icon gallery and returns the chosen graphics in selection order. */
export declare function pickOfficeIcon(host: HTMLElement | ShadowRoot, labels?: IconPickerLabels): Promise<PickedOfficeIcon[]>;
export {};
