import { type SparklineType } from 'ooxml-core/xlsx';
import { type EditorContext } from 'ooxml-core/xlsx/ui';
export declare function openCreateSparklines(ctx: EditorContext, type?: SparklineType): Promise<boolean | undefined>;
export declare function openSparklineSettings(ctx: EditorContext): Promise<boolean | undefined>;
