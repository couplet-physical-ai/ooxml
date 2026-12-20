import type { NotificationSettings } from 'ooxml-core/teams';
import { type TeamsI18n } from '../i18n/translator.js';
export type DesktopPermission = NotificationPermission | 'unsupported';
/** What this browser currently allows; safe where the Notification API is missing. */
export declare const desktopPermission: () => DesktopPermission;
/** Level, sound and desktop permission controls. Native radios keep keyboard and screen readers. */
export declare function notificationChoices(settings: NotificationSettings, permission: DesktopPermission, handlers: {
    change: (next: Partial<NotificationSettings>) => void;
    requestPermission: () => void;
}, i18n?: TeamsI18n): import("lit").TemplateResult<1>;
