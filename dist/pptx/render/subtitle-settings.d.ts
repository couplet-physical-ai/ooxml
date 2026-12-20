import type { ViewerOptions, ViewerOptionsStore } from './options/index.js';
export declare const SUBTITLE_LANGUAGES: readonly ['auto', 'en-US', 'en-GB', 'fr-FR', 'de-DE', 'es-ES', 'pt-BR', 'it-IT', 'ja-JP', 'ko-KR', 'zh-CN'];
export interface SubtitleSettings {
    spokenLanguage: string;
}
/** Render familiar language names while keeping browser recognition codes in state. */
export declare function subtitleLanguageLabel(language: string): string;
export interface SubtitleSettingsLabels {
    title: string;
    language: string;
    browserLanguage: string;
    description: string;
    apply: string;
    cancel: string;
}
/** Browser recognition settings, independent of caption visibility and deck metadata. */
export declare function normalizeSubtitleSettings(settings?: Partial<SubtitleSettings>): SubtitleSettings;
export declare function subtitleSettingsFromOptions(options?: ViewerOptions): SubtitleSettings;
export declare function updateSubtitleSettings(store: Pick<ViewerOptionsStore, 'setValue'>, settings: SubtitleSettings): void;
export declare function subtitleRecognitionLanguage(settings: SubtitleSettings, browserLanguage?: string): string;
export declare function subtitleSettingsLabels(t: (key: string) => string): SubtitleSettingsLabels;
//# sourceMappingURL=subtitle-settings.d.ts.map