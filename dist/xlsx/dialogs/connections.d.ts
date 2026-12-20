import type { DataConnection } from 'ooxml-core/xlsx';
import { target } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
type Target = NonNullable<ReturnType<typeof target>>;
/** Refreshes one connection through the host provider; returns a summary line key and vars. */
export declare function refreshConnection(ctx: EditorContext, t: Target, connection: DataConnection): Promise<{
    ok: boolean;
    message: string;
}>;
export declare function openConnections(ctx: EditorContext): Promise<undefined>;
export {};
