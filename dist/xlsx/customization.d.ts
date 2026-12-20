/**
 * `<xlsx-editor>`'s `customization` property: the shared contract of `ooxml-core/embedding`
 * bound to Excel. Capabilities hide their commands through the command registry (so the ribbon,
 * Tell me, the context menus, the shortcuts and the title bar all refuse them) and remove their
 * File tab pages; `ribbon.hiddenTabs` removes native tabs (`file` takes the backstage and the
 * commands that only open it); `backstage.extraPages` and `contextMenu.extraCommands` reach the
 * File tab and the cell menu.
 */
import { type PeopleDirectoryProvider } from 'ooxml-core/embedding';
import { type EditorContext, type ExcelBackstagePage, type ExcelCustomization, type ExcelMenuCommand, type ExcelMenuContext, type ExcelMenuKind } from 'ooxml-core/xlsx/ui';
import type { HostAccountProfile, HostHelpLinks, ProofingProviders } from 'ooxml-core/embedding';
/** A customisation resolved into what each render site asks. */
export interface ResolvedExcelCustomization {
    readonly canEdit: boolean;
    /**
     * Command ids the capabilities (and a hidden File tab) hide, unioned with `hiddenActions` by
     * the registry.
     */
    readonly commands: ReadonlySet<string>;
    readonly backstagePages: ReadonlySet<string>;
    readonly extraPages: readonly ExcelBackstagePage[];
    readonly menuCommands: readonly ExcelMenuCommand[];
    /** The native tabs the host removed (`ribbon.hiddenTabs`), `file` included. */
    readonly hiddenTabs: ReadonlySet<string>;
    /** True when `file` is hidden: the File tab and its backstage are gone. */
    readonly fileHidden: boolean;
    /** Help tab buttons without a host link. */
    readonly hiddenHelp: ReadonlySet<string>;
    readonly proofing: ProofingProviders;
    readonly account: HostAccountProfile | undefined;
    readonly help: HostHelpLinks;
    /** The host's people directory for @mentions; absent: `@` stays plain text. */
    readonly people: PeopleDirectoryProvider | undefined;
}
/** Resolves a host customisation (none: everything on, nothing added). */
export declare function resolveExcelCustomization(customization?: ExcelCustomization | null): ResolvedExcelCustomization;
export declare const EMPTY_EXCEL_CUSTOMIZATION: ResolvedExcelCustomization;
/** Lets the menus of `ctx` read its editor's customisation (the editor core registers it). */
export declare function provideCustomization(ctx: EditorContext, read: () => ResolvedExcelCustomization): void;
/** The customisation of the editor `ctx` belongs to. */
export declare function customizationOf(ctx: EditorContext): ResolvedExcelCustomization;
/**
 * The `host` option of `openContextMenu` for one menu: the editor's host commands with the
 * context of this opening, or nothing when the host added none.
 */
export declare function hostMenu(ctx: EditorContext, menu: ExcelMenuKind, sheet: number): {
    host?: {
        commands: readonly ExcelMenuCommand[];
        context: ExcelMenuContext;
    };
};
