import type { RibbonControlId } from './customization/ribbon-control-ids.js';
import type { RibbonHomeClusterSpec, RibbonHomeControlSpec } from './ribbon-home-spec.js';
/** Builders shared by the Home family spec tables. */
export declare const control: (id: RibbonControlId, labelKey: string, fallback: string, testId?: string, extra?: Partial<RibbonHomeControlSpec>) => RibbonHomeControlSpec;
export declare const strip: (...controls: RibbonHomeControlSpec[]) => RibbonHomeClusterSpec;
/** A column of small, captioned rows (Office's three-row groups). */
export declare const column: (...controls: RibbonHomeControlSpec[]) => RibbonHomeClusterSpec;
export declare const pills: (chrome: string | undefined, ...controls: RibbonHomeControlSpec[]) => RibbonHomeClusterSpec;
export declare const text: (key: string, fallback: string) => {
    key: string;
    fallback: string;
};
//# sourceMappingURL=ribbon-home-family-helpers.d.ts.map