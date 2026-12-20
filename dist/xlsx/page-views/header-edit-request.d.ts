import type { Worksheet } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** The Page Layout view consumes the request after mounting the new header bands. */
export declare function requestHeaderEdit(ctx: EditorContext, sheet: Worksheet): void;
export declare function takeHeaderEditRequest(ctx: EditorContext): boolean;
export declare function hasHeaderEditRequest(ctx: EditorContext): boolean;
