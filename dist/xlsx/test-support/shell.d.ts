import { type Workbook } from 'ooxml-core/xlsx';
import type { Command } from 'ooxml-core/xlsx/ui';
import { EditorCore } from '../editor-core.js';
export interface ShellFixture {
    core: EditorCore;
    host: HTMLElement;
    events: {
        type: string;
        detail: unknown;
    }[];
}
/** A core with `workbook` loaded (a blank one by default) and every public event recorded. */
export declare function shellFixture(workbook?: Workbook | null): ShellFixture;
/** A command that records its runs; `state` drives enabled/checked/value. */
export declare function spyCommand(id: string, extra?: Partial<Command>): Command & {
    runs: unknown[];
};
/** Lets queued microtasks (debounced renders) run. */
export declare const flush: () => Promise<void>;
