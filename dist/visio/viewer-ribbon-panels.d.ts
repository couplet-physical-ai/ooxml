import { type ResolvedVisioCustomization } from './viewer-customization.js';
import { type ScreenTipStyle } from './viewer-screen-tips.js';
/** What a panel built on first show needs from the viewer to match the rest of the ribbon. */
export interface RibbonPanelContext {
    /** The viewer's shadow root (where the inline galleries were fitted). */
    readonly root: ShadowRoot;
    /** The ribbon, which knows the language it was last translated to. */
    readonly ribbon: HTMLElement;
    readonly screenTips: ScreenTipStyle;
    readonly customization: ResolvedVisioCustomization;
}
/**
 * Gives panels the ribbon built after the viewer prepared it everything the viewer did to the
 * rest: KeyTips (from the English labels, so first), the ribbon's language, the ScreenTip style,
 * the host's capabilities and the inline galleries' width. The viewer then renders its state.
 */
export declare function prepareRibbonPanels(panels: readonly HTMLElement[], context: RibbonPanelContext): void;
/**
 * Gives menus that built their items on first open what the rest of the ribbon has: the ribbon's
 * language, the ScreenTip style and the host's capabilities. Menu items take no KeyTips.
 */
export declare function prepareRibbonMenus(menus: readonly HTMLElement[], context: Omit<RibbonPanelContext, 'root'>): void;
