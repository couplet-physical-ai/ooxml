import type { SvgText } from './chart-svg-primitives.js';
/**
 * Split `label` on `\n` into stacked single-line labels. A single-line label is
 * returned as-is (same object). A vertically centred label (`central` /
 * `middle`) stays centred as a block; otherwise `y` is the first line's
 * baseline and the rest stack below it.
 */
export declare function splitLabelLines(label: SvgText): SvgText[];
//# sourceMappingURL=chart-label-lines.d.ts.map