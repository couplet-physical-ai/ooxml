import { type FunctionInfo } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface InsertFunctionProps {
    category?: string;
    fn?: string;
}
export declare const FUNCTION_CATEGORIES: () => string[];
/** Functions matching a search (name first, then description words), like Excel's Go. */
export declare function searchFunctions(query: string): FunctionInfo[];
export declare function openInsertFunction(ctx: EditorContext, props?: InsertFunctionProps): Promise<string | undefined>;
