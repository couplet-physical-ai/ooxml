import { OfficeElement } from '../base.js';
import type { OfficeSelectOption } from '../form/select.js';
export type OfficeFindInputEvent = CustomEvent<{
    query: string;
}>;
export type OfficeFindStepEvent = CustomEvent<{
    direction: 'next' | 'previous';
}>;
export type OfficeFindOptionsEvent = CustomEvent<{
    replacement: string;
    scope: string;
    matchCase: boolean;
}>;
export type OfficeFindReplaceEvent = CustomEvent<{
    mode: 'current' | 'all';
}>;
/**
 * `<office-ui-find-bar>`: Office's on-demand Find bar under the ribbon. Shown while `open`;
 * `show()` opens it and selects the query. Enter steps to the next result, Shift+Enter to the
 * previous; Escape clears a query, or closes the bar when it is already empty. Attributes:
 * `open`, `label`, `input-label`, `placeholder`, `maxlength`, `disabled`, `navigation-disabled`,
 * `previous-label`, `next-label`, `close-label`. Properties: `value`, `status`, `statusTitle`.
 * Events: `office-find-input` `{ query }`, `office-find-step` `{ direction }`, `office-find-close`.
 * Opt-in `replace-mode` adds a multiline `replacement`, `scope`/`scopeOptions`, `matchCase`,
 * `match-case-disabled`, `replace-disabled`, `replace-all-disabled`, `replacement-maxlength`
 * and inert `error` text. `office-find-options` reports replacement/scope/matchCase;
 * `office-find-replace` requests current/all. The host owns matching and edit transactions.
 */
export declare class OfficeUiFindBar extends OfficeElement {
    static shadowRootOptions: {
        clonable?: boolean;
        customElementRegistry?: CustomElementRegistry | null;
        mode: ShadowRootMode;
        serializable?: boolean;
        slotAssignment?: SlotAssignmentMode;
        delegatesFocus: boolean;
    };
    static styles: import("lit").CSSResult[];
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        navigationDisabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        label: {
            type: StringConstructor;
        };
        inputLabel: {
            attribute: string;
            type: StringConstructor;
        };
        placeholder: {
            type: StringConstructor;
        };
        maxlength: {
            type: StringConstructor;
        };
        previousLabel: {
            attribute: string;
            type: StringConstructor;
        };
        nextLabel: {
            attribute: string;
            type: StringConstructor;
        };
        closeLabel: {
            attribute: string;
            type: StringConstructor;
        };
        value: {
            attribute: boolean;
        };
        status: {
            attribute: boolean;
        };
        statusTitle: {
            attribute: boolean;
        };
        replaceMode: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        replacement: {
            attribute: boolean;
        };
        replacementMaxlength: {
            attribute: string;
            type: NumberConstructor;
        };
        scope: {
            attribute: boolean;
        };
        scopeOptions: {
            attribute: boolean;
        };
        matchCase: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        matchCaseDisabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        replaceDisabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        replaceAllDisabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        error: {
            attribute: boolean;
        };
    };
    open: boolean;
    disabled: boolean;
    navigationDisabled: boolean;
    label: string | null;
    inputLabel: string | null;
    placeholder: string | null;
    maxlength: string | null;
    previousLabel: string | null;
    nextLabel: string | null;
    closeLabel: string | null;
    value: string;
    status: string;
    statusTitle: string;
    replaceMode: boolean;
    replacement: string;
    replacementMaxlength: number;
    scope: string;
    scopeOptions: OfficeSelectOption[];
    matchCase: boolean;
    matchCaseDisabled: boolean;
    replaceDisabled: boolean;
    replaceAllDisabled: boolean;
    error: string;
    constructor();
    private get input();
    /** Open, focus the field and select its query. */
    show(): void;
    /** Close and emit `office-find-close`. */
    close(): void;
    private step;
    private onInput;
    private onKey;
    private replaceOptions;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineFindBar: import("../index.js").Definer;
