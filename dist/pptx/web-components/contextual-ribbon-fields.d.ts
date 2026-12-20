import type { PptxElement } from 'ooxml-core/pptx';
import type { RibbonGroupId } from '../render/customization/ribbon-control-ids.js';
import type { PictureRibbonState } from './picture-ribbon-state.js';
export interface ContextualControls {
    host: HTMLElement;
    group: RibbonGroupId;
    state: PictureRibbonState;
    nodeIds: readonly string[];
    begin: () => AbortSignal;
    close: () => void;
}
export declare function ribbonFields(context: ContextualControls): {
    text: (key: string, fallback: string) => string;
    unavailable: string;
    patch: (value: Partial<PptxElement>) => void;
    command: (name: string, label: string, run: () => void, reason?: string, icon?: string) => import("lit").TemplateResult<1>;
    number: (name: string, label: string, value: number | undefined, min: number, max: number, step: number | 'any', write: (number: number) => void, reason?: string) => import("lit").TemplateResult<1>;
    toggle: (name: string, label: string, value: boolean, write: (checked: boolean) => void, reason?: string) => import("lit").TemplateResult<1>;
    select: (name: string, label: string, value: string, options: readonly (readonly [string, string])[], write: (selected: string) => void, reason?: string) => import("lit").TemplateResult<1>;
    color: (name: string, label: string, value: string, write: (hex: string) => void, reason?: string) => import("lit").TemplateResult<1>;
    available: boolean;
};
export type ContextualFields = ReturnType<typeof ribbonFields>;
//# sourceMappingURL=contextual-ribbon-fields.d.ts.map