/**
 * 3D-text (WordArt format-text-effects) inspector option lists: the OOXML bevel
 * preset catalogue and the surface-material preset catalogue, each with display
 * labels. Framework-free pure data, consumed by every binding's Text 3D
 * properties panel (React / Vue / Angular).
 */
import type { BevelPresetType, MaterialPresetType } from 'ooxml-core/pptx';
export declare const BEVEL_PRESETS: ReadonlyArray<{
    value: BevelPresetType;
    label: string;
    /** Translation key for `label`; bindings paint the translated name. */
    labelKey: string;
}>;
export declare const MATERIAL_PRESETS: ReadonlyArray<{
    value: MaterialPresetType | '';
    label: string;
    /** Translation key for `label`; bindings paint the translated name. */
    labelKey: string;
}>;
//# sourceMappingURL=text-3d-presets.d.ts.map