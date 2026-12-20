import type { LinkedDataCard } from 'ooxml-core/xlsx';
import { target, type EditorContext } from 'ooxml-core/xlsx/ui';
export declare function editPictureAltText(ctx: EditorContext, current: NonNullable<ReturnType<typeof target>>, initial: string): Promise<void>;
export declare function showLinkedData(ctx: EditorContext, card: LinkedDataCard): Promise<void>;
