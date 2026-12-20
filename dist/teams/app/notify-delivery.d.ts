import type { ActivityItem, NotificationSettings } from 'ooxml-core/teams';
import { type TeamsI18n } from '../i18n/translator.js';
/** The browser features delivery uses, injectable so the rules are testable without a browser. */
export interface DeliveryEnv {
    /** The tab is in the background (the Page Visibility API). */
    hidden: () => boolean;
    /** The Notification API permission, or `unsupported`. */
    permission: () => NotificationPermission | 'unsupported';
    /** Show a desktop notification; `onClick` runs when it is clicked. */
    show: (title: string, options: {
        body: string;
        tag: string;
    }, onClick: () => void) => void;
    beep: () => void;
}
export interface DeliveryActions {
    /** An in-app toast for the item. */
    toast: (item: ActivityItem) => void;
    /** Open the item (what clicking a notification does). */
    open: (item: ActivityItem) => void;
}
/**
 * Announce an item the core decided to notify about (level and Do not disturb are already
 * applied there). A visible tab gets an in-app toast; a hidden tab gets a desktop notification
 * when permission was granted. The sound plays in both cases when it is on.
 */
export declare function deliverNotification(item: ActivityItem, settings: Pick<NotificationSettings, 'sound'>, env: DeliveryEnv, actions: DeliveryActions, i18n?: TeamsI18n): 'toast' | 'desktop' | 'none';
/** The real browser, with every access guarded. */
export declare function browserDeliveryEnv(): DeliveryEnv;
