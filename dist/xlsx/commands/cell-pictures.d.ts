import { target, type Command, type EditorContext } from 'ooxml-core/xlsx/ui';
type Target = NonNullable<ReturnType<typeof target>>;
export declare function insertCellPicture(ctx: EditorContext, current: Target, file: File): Promise<void>;
export declare function cellPictureCommands(): Command[];
export {};
