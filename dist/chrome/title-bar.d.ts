import { type PropertyValues, type TemplateResult } from 'lit';
import { OfficeElement } from '../base.js';
import { type OfficeTitleBarCommand, type OfficeTitleBarPlacement, type OfficeTitleBarState } from './title-bar-types.js';
export * from './title-bar-types.js';
/**
 * `<office-ui-title-bar>`: Office's title bar above the ribbon (app mark, AutoSave, Quick
 * Access Toolbar, file name and status, centred command search, `actions`, `collaboration` and
 * `account` slots). Controlled: set `state` (`OfficeTitleBarState`, every string translated); the bar
 * owns no effects. The `centered` attribute puts the file name in the middle of the bar.
 * `placement="belowRibbon"` renders only the Quick Access row and hides
 * itself (`data-empty`) while that row is empty. The `mobile-quick-access` attribute keeps the
 * app mark, Quick Access buttons and document name and status visible in the phone layout.
 * Events (bubbling, composed; static names let a
 * product subclass keep its published ones): `office-autosave-toggle`, `office-command`
 * `{ command }` from a Quick Access button and `office-command-search` `{ query, command? }`.
 * Override `activate(id)` to route Quick Access buttons differently and `rendered()` to mirror
 * state onto the host. Tokens: `--office-title-bar-*`. The search query stays local to the bar,
 * so hosts never round-trip keystrokes; they receive one request per commit.
 */
export declare class OfficeUiTitleBar extends OfficeElement {
    static autosaveEvent: string;
    static commandEvent: string;
    static searchEvent: string;
    /** Inner controls; a product subclass may use its own aliased tags. */
    static switchTag: string;
    static searchTag: string;
    static styles: import("lit").CSSResult[];
    static properties: {
        placement: {
            type: StringConstructor;
            noAccessor: boolean;
        };
        stop: {
            state: boolean;
        };
        found: {
            state: boolean;
        };
        active: {
            state: boolean;
        };
        resultsOpen: {
            state: boolean;
        };
        searchExpanded: {
            state: boolean;
        };
        live: {
            state: boolean;
        };
    };
    stop: string;
    found: readonly OfficeTitleBarCommand[];
    active: number;
    resultsOpen: boolean;
    searchExpanded: boolean;
    live: string;
    private model;
    private wasCollapsed;
    constructor();
    get state(): OfficeTitleBarState;
    set state(value: OfficeTitleBarState | null | undefined);
    /** Read from the attribute, so a subclass that intercepts attribute changes still sees it. */
    get placement(): OfficeTitleBarPlacement;
    set placement(value: OfficeTitleBarPlacement);
    /** The search field inside the bar, for hosts that move focus to it (Alt+Q). */
    get searchField(): HTMLElement;
    /** A Quick Access button was pressed; subclasses may route by id. */
    activate(id: string): void;
    /** Called after every render; subclasses mirror state onto the host here. */
    rendered(): void;
    private enabledButtons;
    private onQatFocus;
    private onQatKey;
    private quickAccess;
    private get query();
    private openResults;
    private closeResults;
    private expandSearch;
    private onSearchFocus;
    private commit;
    private onSearchKey;
    private onSearchBlur;
    private results;
    private searchBox;
    private autosave;
    protected willUpdate(changed: PropertyValues<this>): void;
    protected updated(): void;
    protected render(): TemplateResult<1>;
}
export declare const defineTitleBar: import("../index.js").Definer;
