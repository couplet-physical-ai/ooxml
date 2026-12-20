import type { OfficeUiColorGrid } from '../../controls.js';
import type { OFFICE_ALIAS_TAGS } from './office-token-bridge.js';
/**
 * The `pptx-ui-*` tags of controls that moved to `ooxml-ui` (`office-ui-*`). Each tag is a thin
 * subclass of the shared element, registered under the published pptx name so bindings, tests
 * and hosts keep the same attributes, properties, events and test ids. Differences are translated
 * here, never in callers: event names and test ids through the shared elements' static fields,
 * i18n keys and positioning through the `state` setter. The alias decision is recorded in `docs/shared/ooxml-ui-plan.md` (pptx tags).
 */
type Ctor = CustomElementConstructor;
export declare function base(registry: CustomElementRegistry, define: (r: CustomElementRegistry) => void, tag: string): Ctor;
/** A subclass of the shared element carrying the pptx token bridge in its own shadow root. */
export declare function bridged(Base: Ctor, tag: (typeof OFFICE_ALIAS_TAGS)[number]): Ctor;
/** Plain aliases: same contract, new implementation. */
export declare function definePptxCheckbox(registry: CustomElementRegistry): void;
export declare function definePptxSwitch(registry: CustomElementRegistry): void;
export declare function definePptxRadio(registry: CustomElementRegistry): void;
/** PowerPoint's name for the shared place switcher of File > Open (`<office-ui-open-places>`; see `render/cloud-open`). */
export declare function definePptxOpenPlaces(registry: CustomElementRegistry): void;
/** PowerPoint's name for File > Account's connected storage list (`<office-ui-connected-services>`). */
export declare function definePptxConnectedServices(registry: CustomElementRegistry): void;
export declare function definePptxSearchField(registry: CustomElementRegistry): void;
/** PowerPoint's name for the shared colour grid; `themeColorGridView` feeds it a deck's theme. */
export type PptxUiColorGridElement = OfficeUiColorGrid;
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-color-grid': PptxUiColorGridElement;
    }
}
export declare function definePptxColorGrid(registry: CustomElementRegistry): void;
/** Same contract: `<option>`/`<optgroup>` children, the ribbon variants and font pickers. */
export declare function definePptxSelect(registry: CustomElementRegistry): void;
/** `data-ribbon-control` and `toggle-request { id, checked }` stay the published contract. */
export declare function definePptxRibbonToggle(registry: CustomElementRegistry): void;
export declare function definePptxDialogFooter(registry: CustomElementRegistry): void;
export declare function definePptxCompatToasts(registry: CustomElementRegistry): void;
export declare function definePptxReadOnlyBanner(registry: CustomElementRegistry): void;
/**
 * PowerPoint's security bar for linked pictures and media (`<office-ui-message-bar>`). Its only
 * state is the translator; the strings are PowerPoint's. Enable Content emits
 * `external-content-request` `{ id: 'action' }`, the close button `{ id: 'close' }`; route them
 * with `dispatchExternalContentBarIntent`.
 */
export declare function definePptxExternalContentBar(registry: CustomElementRegistry): void;
export declare function definePptxPasteOptions(registry: CustomElementRegistry): void;
/**
 * `pptx-ui-ribbon-command`: `data-ribbon-control` and `command-request { id }` stay the published
 * contract; `compact` maps onto the shared small size and the default onto the large one; the
 * menu chevron follows `RIBBON_MENU_COMMAND_IDS` unless `caret` says otherwise.
 */
export declare function definePptxRibbonCommand(registry: CustomElementRegistry): void;
/**
 * `pptx-ui-ribbon-group`: `launcher-request { id }` (the `data-ribbon-group` id) and
 * `ribbon-collapse-toggle` stay the published events; the `data-pptx-chrome` hooks stay.
 */
export declare function definePptxRibbonGroup(registry: CustomElementRegistry): void;
/**
 * `pptx-ui-context-menu`: the shared menu's controlled mode with `menu-request` and `menu-close`,
 * and markers limited to the `data-pptx-*` namespace.
 */
export declare function definePptxContextMenu(registry: CustomElementRegistry): void;
/**
 * The export progress modal: the shared progress dialog under its pptx name, `export-cancel` and
 * the `pptx-export-progress-*` test ids, with the pptx export strings.
 */
export declare function definePptxExportProgress(registry: CustomElementRegistry): void;
export {};
//# sourceMappingURL=office-aliases.d.ts.map