import type { RibbonControlId } from './customization/index.js';
import type { RibbonGroupView } from './ribbon-command-view.js';
/** Shared Help ordering and presentation. Hosts own dialog availability and actions. */
export declare const HELP_RIBBON_COMMANDS: readonly {
    id: RibbonControlId;
    labelKey: string;
    icon: string;
}[];
/** Which Help commands the binding can open; the others are left out of the tab. */
export interface HelpRibbonState {
    /** The Options dialog is available (`isDialogAvailable(customization, 'options')`). */
    options: boolean;
    /**
     * The keyboard shortcuts reference can open. Default true; a binding whose shortcuts are a tab
     * of the Options dialog passes the Options availability.
     */
    shortcuts?: boolean;
}
/** The Help tab for `pptx-ui-ribbon-section`: one group of compact commands, in shared order. */
export declare function buildHelpRibbon(t: (key: string) => string, state: HelpRibbonState): RibbonGroupView[];
//# sourceMappingURL=ribbon-help-commands.d.ts.map