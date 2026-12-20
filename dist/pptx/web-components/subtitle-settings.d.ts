import type { SubtitleSettings, SubtitleSettingsLabels } from '../render/index.js';
export interface PptxUiSubtitleSettingsElement extends HTMLElement {
    settings: SubtitleSettings;
    labels: SubtitleSettingsLabels;
    languageDisabled: boolean;
}
export type SubtitleSettingsChangeEvent = CustomEvent<SubtitleSettings>;
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-subtitle-settings': PptxUiSubtitleSettingsElement;
    }
}
/** Shared trigger and modal. Hosts own preferences; Apply emits one controlled update. */
export declare function definePptxSubtitleSettings(registry: CustomElementRegistry): void;
//# sourceMappingURL=subtitle-settings.d.ts.map