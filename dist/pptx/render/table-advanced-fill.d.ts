/**
 * table-advanced-fill.ts - framework-agnostic option lists + shared class tokens
 * for the advanced (gradient / pattern) table-cell fill inspector.
 *
 * Pure data: the fill-mode and gradient-type value lists (value + i18n key, no
 * localised label), the pattern-preset subset shown in the picker, and the
 * shared Tailwind class-token strings the React panel reused from InspectorPane.
 * Ported from the React viewer's
 * `inspector/table-cell-advanced-fill-constants.ts` so React, Vue, and Angular
 * consume one copy. No framework imports.
 */
import type { PptxTableCellStyle } from 'ooxml-core/pptx';
export declare const SEL = "bg-muted border border-border rounded px-2 py-1 text-[11px] w-full";
export declare const NUM = "flex-1 bg-muted border border-border rounded px-1.5 py-0.5 w-full text-[11px]";
export declare const LBL = "text-muted-foreground text-[11px]";
export declare const SECTION_HEADING = "text-[11px] uppercase tracking-wide text-muted-foreground";
export declare const FILL_MODE_OPTIONS: Array<{
    value: PptxTableCellStyle['fillMode'];
    i18nKey: string;
}>;
export declare const GRADIENT_TYPE_OPTIONS: Array<{
    value: string;
    i18nKey: string;
}>;
export declare const PATTERN_OPTIONS: ("cross" | "dashDnDiag" | "dashHorz" | "dashUpDiag" | "dashVert" | "diagBrick" | "diagCross" | "divot" | "dkDnDiag" | "dkHorz" | "dkUpDiag" | "dkVert" | "dnDiag" | "dotDmnd" | "dotGrid" | "horz" | "horzBrick" | "lgCheck" | "lgConfetti" | "lgGrid" | "ltDnDiag" | "ltHorz" | "ltUpDiag" | "ltVert" | "narHorz" | "narVert" | "openDmnd" | "pct10" | "pct20" | "pct25" | "pct30" | "pct40" | "pct5" | "pct50" | "pct60" | "pct70" | "pct75" | "pct80" | "pct90" | "plaid" | "shingle" | "smCheck" | "smConfetti" | "smGrid" | "solidDmnd" | "sphere" | "trellis" | "upDiag" | "vert" | "wave" | "wdDnDiag" | "wdHorz" | "wdUpDiag" | "wdVert" | "weave" | "zigZag")[];
//# sourceMappingURL=table-advanced-fill.d.ts.map