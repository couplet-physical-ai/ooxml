import type { OfficeOptionControl, OptionRowHost } from './options-controls.js';
export interface OrderedListLabels {
    addLabel: string;
    availableLabel: string;
    removeLabel: string;
    moveUpLabel: string;
    moveDownLabel: string;
    emptyLabel: string;
}
export declare function orderedList(host: OptionRowHost, control: Extract<OfficeOptionControl, {
    kind: 'ordered-list';
}>, disabled: boolean): import("lit").TemplateResult<1>;
