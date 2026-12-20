import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { type AlertAnswer, type AlertStyle } from './alert.js';
import type { ValidationAlertRequest } from '../surface-actions.js';
export interface AlertQuery {
    style: AlertStyle;
    message: string;
    title?: string | undefined;
    ref: string;
    sheet: number;
    sheetName: string;
    value: string;
}
type Opener = ((request: ValidationAlertRequest) => void) | undefined;
/** Makes `ctx` a surface: its alerts go to the opener `current()` returns, never to the canvas. */
export declare function routeValidationAlerts(ctx: EditorContext, current: () => Opener): void;
/**
 * Asks for the user's answer: a promise for the built-in alert, or an immediate answer when the
 * surface has no host opener (Retry) or the opener throws.
 */
export declare function requestValidationAlert(ctx: EditorContext, query: AlertQuery): AlertAnswer | Promise<AlertAnswer>;
export {};
