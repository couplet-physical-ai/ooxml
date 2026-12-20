/** The reason a tab the host removed carries on its panel (`data-tab-hidden-by`). */
export declare const HOST_TAB_HIDDEN_REASON = "host";
/** Applies the host's hidden tabs to `ribbon`; an empty set shows every native tab again. */
export declare function applyHostRibbonTabs(ribbon: HTMLElement, hidden: ReadonlySet<string>): void;
/**
 * True when `node` sits in a native tab the host removed, so ribbon search (Tell me) can skip a
 * command whose only home is there. A copy of the command in a visible tab still counts.
 */
export declare function inHostHiddenTab(node: Element): boolean;
