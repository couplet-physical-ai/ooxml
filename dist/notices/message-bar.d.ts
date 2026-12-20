import { OfficeElement } from '../base.js';
export interface OfficeMessageBarState {
    /**
     * `security` draws Office's shield on the yellow bar, `risk` on the red one Office shows for
     * content it blocks outright; mirrored onto the host's `data-kind`.
     */
    kind: 'security' | 'risk' | 'info';
    /** Translated bold lead, for example "SECURITY WARNING". */
    title: string;
    /** Translated message. */
    message: string;
    /** Translated label of the one action button, for example "Enable Content"; omitted, no button. */
    actionLabel?: string;
    /** Translated accessible name of the close button. */
    closeLabel?: string;
}
export type OfficeMessageBarIntent = {
    id: 'action' | 'close';
};
/**
 * `<office-ui-message-bar>`: the Office Message Bar under the ribbon, as Word, Excel and PowerPoint
 * show it for blocked content ("SECURITY WARNING  ...  [Enable Content]  x"). Controlled: the
 * host decides what the action does and when the bar goes away. Each activation emits
 * `office-message-bar-request` with an {@link OfficeMessageBarIntent}. Text arrives translated;
 * the event name and test id prefix are static fields a product subclass may override. Children
 * (a Details button, say) show after the message.
 */
export declare class OfficeUiMessageBar extends OfficeElement {
    static requestEvent: string;
    static testIdPrefix: string;
    static styles: import("lit").CSSResult[];
    private model;
    get state(): OfficeMessageBarState;
    set state(value: OfficeMessageBarState);
    private send;
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineMessageBar: import("../index.js").Definer;
