import { type Workbook } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface TestContext extends EditorContext {
    readonly events: {
        type: string;
        detail: unknown;
    }[];
    readonly toasts: string[];
    setReadOnly(value: boolean): void;
    /** Simulates the shell's model-change fan-out. */
    notify(change?: unknown): void;
}
export declare function interpolate(text: string, vars?: Record<string, string | number>): string;
export declare function createTestContext(workbook?: Workbook, doc?: Document): TestContext;
