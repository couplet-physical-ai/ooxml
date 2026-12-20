import type { PropertyValues } from 'lit';
import { EditorDebugger } from './debugger.js';
import { VbaEditorBase } from './editor-base.js';
export { IMMEDIATE_LINES } from './editor-immediate.js';
export { VBA_EDITOR_EVENTS } from './editor-base.js';
/**
 * `<office-ui-vba-editor>`: the VBA editor window. The Project Explorer and the Properties window
 * on the side, a code pane per opened module (`office-ui-vba-code-pane`), the Immediate window
 * and the error list below, with splitters between them (drag, or arrow keys) and a button that
 * hides the bottom panel. The host owns the project (`project`), the language service
 * (`highlighter`, and each module's `procedures` and `diagnostics`) and the runtime (`running`,
 * `appendImmediate`, and the statements typed in the Immediate window: set
 * `immediateDisabledReason` when there is nothing to run them); the editor reports what the user
 * did (see {@link VBA_EDITOR_EVENTS}). A locked project lists nothing; a read-only one shows its
 * code but changes nothing. Docked by default; `modal` makes it a full-window dialog (for small
 * screens) that keeps Tab inside and closes on Escape. F5 runs, F6 moves between the regions.
 * `note` is a line the host shows under the toolbar (a read-only project's reason wins).
 */
export declare class OfficeUiVbaEditor extends VbaEditorBase {
    readonly debug: EditorDebugger;
    private get debuggerEnabled();
    protected willUpdate(changed: PropertyValues<this>): void;
    disconnectedCallback(): void;
    protected run(): void;
    private debugAction;
    /** Opens the condition of a line's breakpoint, setting the breakpoint when there is none. */
    private editCondition;
    /** A paused macro holds the session, so the host could only answer after it ends. */
    private printPaused;
    protected debugShortcut(event: KeyboardEvent): boolean;
    protected render(): import("lit").TemplateResult;
}
export declare const defineVbaEditor: import("../../index.js").Definer;
