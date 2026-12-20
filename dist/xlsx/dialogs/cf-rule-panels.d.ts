import type { CellAddress, ConditionalRule, DifferentialStyle } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export type PanelRead = ConditionalRule | {
    error: string;
    control: HTMLElement;
    vars?: Record<string, string | number>;
};
export interface RulePanel {
    element: HTMLElement;
    /** Whether the panel's rules take a differential style (Format... button). */
    styled: boolean;
    load(rule: ConditionalRule): void;
    read(style: DifferentialStyle): PanelRead;
    focus(): void;
}
/** Cell contents rules; a formula operand's relative references are measured from `base`. */
export declare function containsPanel(ctx: EditorContext, base?: CellAddress): RulePanel;
export declare function topPanel(ctx: EditorContext): RulePanel;
export declare function averagePanel(ctx: EditorContext): RulePanel;
export declare function uniquePanel(ctx: EditorContext): RulePanel;
/** The formula rule; its relative references are measured from `base`, the rule's top left cell. */
export declare function formulaPanel(ctx: EditorContext, base?: CellAddress): RulePanel;
