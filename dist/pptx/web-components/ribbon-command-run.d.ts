/**
 * Run a `ribbon:<control id>` search command: select the control's tab through the tab row
 * (so each binding switches tabs its own way), wait for the tab to be drawn, then press the
 * control as a click would. Returns false for any other command, so the host routes it.
 */
export declare function runRibbonControl(root: ParentNode, command: string): boolean;
//# sourceMappingURL=ribbon-command-run.d.ts.map