import { type TeamsI18n } from '../i18n/translator.js';
export declare function workbookActions(state: {
    editing: boolean;
    saving: boolean;
    canShare: boolean;
}, actions: {
    toggle(): void;
    share(): void;
    download(): void;
    cancel(): void;
}, i18n?: TeamsI18n): import("lit").TemplateResult<1>;
