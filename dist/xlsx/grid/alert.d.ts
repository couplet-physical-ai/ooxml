import type { EditorContext } from 'ooxml-core/xlsx/ui';
export type AlertStyle = 'stop' | 'warning' | 'information';
export type AlertAnswer = 'retry' | 'cancel' | 'yes' | 'no' | 'ok';
export declare function showValidationAlert(ctx: EditorContext, style: AlertStyle, message: string, title?: string): Promise<AlertAnswer>;
