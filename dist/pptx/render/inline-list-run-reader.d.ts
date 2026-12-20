import type { TextSegment, TextStyle } from 'ooxml-core/pptx';
import type { InlineListSession } from './inline-list-types.js';
/** Reads authored inline nodes only; no writes and no computed-style flattening. */
export declare function readInlineListRuns(session: InlineListSession, block: HTMLElement, bodyStyle?: TextStyle): {
    runs: TextSegment[];
    origins: Node[];
    unchanged: boolean;
} | undefined;
//# sourceMappingURL=inline-list-run-reader.d.ts.map