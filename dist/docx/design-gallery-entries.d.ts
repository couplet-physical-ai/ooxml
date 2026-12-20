import type { loadThemePresets } from 'ooxml-core/drawingml';
import { type DesignEdit, type WordDesignScheme } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core.js';
import type { DesignMenu } from './design-ribbon-controls.js';
export type Presets = Awaited<ReturnType<typeof loadThemePresets>>;
export type Entry = {
    label: string;
    preview: HTMLElement;
    active: boolean;
} & ({
    edit: DesignEdit;
    unavailable?: never;
} | {
    edit?: never;
    unavailable: string;
});
export declare function designEntries(core: EditorCore, kind: Exclude<DesignMenu, 'default'>, { DOCUMENT_THEME_CATALOGUE, THEME_COLOR_PRESETS, THEME_FONT_PRESETS, THEME_EFFECT_PRESETS, sameThemeFormatScheme, }: Presets): Entry[];
export declare function customEntry(core: EditorCore, scheme: WordDesignScheme): Entry;
