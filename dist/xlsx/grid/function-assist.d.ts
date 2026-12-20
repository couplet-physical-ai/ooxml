import { type FunctionInfo } from 'ooxml-core/xlsx';
import type { FormulaField } from './formula-field.js';
/** The edited box in viewport coordinates: the popup opens under it, or above when it must. */
export interface AssistAnchor {
    left: number;
    top: number;
    bottom: number;
}
export interface FunctionAssist {
    update(field: FormulaField, anchor: AssistAnchor): void;
    /** True when the key was consumed by the popup. */
    handleKey(event: KeyboardEvent, field: FormulaField): boolean;
    close(): void;
    isOpen(): boolean;
    destroy(): void;
}
type Translate = (key: string, vars?: Record<string, string | number>) => string;
export declare function createFunctionAssist(doc: Document, container: HTMLElement, t: Translate, catalog?: readonly FunctionInfo[]): FunctionAssist;
export {};
