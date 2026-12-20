import { OfficeElement } from '../base.js';
/**
 * Labelled group of ribbon commands: `role="group"`, `label` is the caption and name. `launcher`
 * adds Office's corner dialog launcher (`launcher="<command>"` emits `office-command`
 * `{ command }`; `launcher-label` names it; `launcher-disabled` disables it). For narrow windows
 * an overflow controller sets `data-collapsed` (the group becomes one button showing `icon` and
 * the label; activating it emits `office-ribbon-collapse-toggle`) and `data-open` (its commands
 * open in a popup at `--office-ribbon-collapse-x/-y`). The group marks itself `data-compact-row`
 * when every command is one line tall (they centre vertically) and `data-stack` when it holds only
 * small drop-down galleries (`[mode="dropdown"]` without `data-command-large`), which stack in
 * columns (`data-stack-beside` when an inline gallery sits next to them). A product may set
 * `data-stack-small` itself to stack small commands three to a column (the group never sets it). Static `launcherEvent`/`collapseEvent` and `launcherDetail()` let a product subclass
 * keep its published events.
 */
export declare class OfficeUiRibbonGroup extends OfficeElement {
    static launcherEvent: string;
    static collapseEvent: string;
    static styles: import("lit").CSSResult[];
    /** The group is configured by attributes, as it always was (see `OfficeElement.watched`). */
    static watched: string[];
    private observer;
    /** The launcher's event detail; null emits nothing. */
    protected launcherDetail(): Record<string, unknown> | null;
    /** The registered icon on the collapsed face; a product subclass may map names. */
    protected iconName(): string;
    connectedCallback(): void;
    disconnectedCallback(): void;
    private observe;
    private measure;
    private onLauncher;
    /** The overflow controller listens for this and owns which popup is open. */
    private onFace;
    /**
     * An open collapsed group shows its commands in the top layer, so a host ancestor with a
     * transform or layout containment cannot become the popup's containing block and shift it away
     * from the group's button (the overflow controller places it with viewport coordinates).
     */
    protected updated(): void;
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineRibbonGroup: import("../index.js").Definer;
