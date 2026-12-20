import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function openPivotInput(ctx: EditorContext, kind: 'name' | 'source' | 'move'): Promise<void>;
export declare function openPivotCondition(ctx: EditorContext): Promise<void>;
export declare function openPivotConnections(ctx: EditorContext): Promise<void>;
export declare function openCalculatedField(ctx: EditorContext): Promise<void>;
