import { type Command, type DrawingAlignment } from 'ooxml-core/xlsx/ui';
export declare const ALIGNMENTS: ReadonlyArray<readonly [DrawingAlignment, string]>;
export declare function arrangeCommands(): Command[];
