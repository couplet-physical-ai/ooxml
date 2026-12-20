import type { Comment } from 'ooxml-core/xlsx';
import type { Command } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
declare const commentAt: (ctx: EditorContext) => Comment | undefined;
export declare function reviewCommands(): Command[];
export { commentAt };
