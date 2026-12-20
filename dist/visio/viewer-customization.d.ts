import { type VisioBackstagePage, type VisioCapabilityId, type VisioCustomization, type VisioMenuCommand } from 'ooxml-core/visio/ui';
import type { ViewerController } from './controller.js';
import type { VisioRibbonAction } from './ribbon-action.js';
/** A customisation resolved into what each render site asks. */
export interface ResolvedVisioCustomization {
    readonly canEdit: boolean;
    /** File tab entries to remove. */
    readonly backstagePages: ReadonlySet<string>;
    /** Ribbon, menu and File tab commands (`command` / `data-backstage-action` ids) to hide. */
    readonly commands: ReadonlySet<string>;
    readonly disabled: ReadonlySet<VisioCapabilityId>;
    readonly extraPages: readonly VisioBackstagePage[];
    readonly menuCommands: readonly VisioMenuCommand[];
    /** The native tabs the host removed (`ribbon.hiddenTabs`), `file` included. */
    readonly hiddenTabs: ReadonlySet<string>;
    /** True when `file` is hidden: the File tab and its backstage are gone. */
    readonly fileHidden: boolean;
}
/** Resolves a host customisation (none: everything on, nothing added). */
export declare function resolveVisioCustomization(customization?: VisioCustomization | null): ResolvedVisioCustomization;
export declare const EMPTY_VISIO_CUSTOMIZATION: ResolvedVisioCustomization;
/** The capability an action needs, when a capability governs it. */
export declare function visioActionCapability(action: VisioRibbonAction): VisioCapabilityId | undefined;
/** True when a disabled capability refuses `action`. */
export declare function visioActionBlocked(resolved: ResolvedVisioCustomization, action: VisioRibbonAction): boolean;
/** Hides (or shows again) the ribbon, menu and File tab commands the capabilities govern. */
export declare function applyVisioCommandVisibility(root: ParentNode, resolved: ResolvedVisioCustomization): void;
/** The element's customisation: the host object and its resolution. */
export declare class ViewerCustomizationState {
    input: VisioCustomization | null;
    resolved: ResolvedVisioCustomization;
    /** Replaces the customisation; false when it is the same object. */
    set(value: VisioCustomization | null): boolean;
}
/**
 * Adds the host commands to the shape or page menu just before it opens, and tidies the
 * separators that capability-hidden entries left.
 */
export declare function syncVisioHostMenu(menu: HTMLElement, target: 'shape' | 'page', resolved: ResolvedVisioCustomization, controller: Pick<ViewerController, 'state'>): void;
/**
 * The Quick Access Toolbar commands to show: the File > Options choices, less the ones a
 * disabled capability removes (Save with `save`), as Word drops its Quick Access Save.
 */
export declare function quickAccessShown<T extends object>(behaviour: T, resolved: ResolvedVisioCustomization): T & {
    'qat-save'?: boolean;
};
