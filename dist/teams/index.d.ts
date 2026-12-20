export * from './activity-feed.js';
export * from './app-rail.js';
export * from './avatar.js';
export * from './base.js';
export * from './call-controls.js';
export * from './calendar-agenda.js';
export * from './calendar-view.js';
export * from './call-grid.js';
export * from './channel-list.js';
export * from './chat-composer.js';
export * from './chat-list.js';
export * from './chat-sidebar.js';
export * from './people-picker.js';
export * from './icons.js';
export * from './prejoin.js';
/** Every tag the team-workspace elements define. */
export declare const TEAMS_TAGS: readonly ['office-ui-avatar', 'office-ui-app-rail', 'office-ui-activity-feed', 'office-ui-channel-list', 'office-ui-chat-list', 'office-ui-chat-composer', 'office-ui-prejoin', 'office-ui-call-grid', 'office-ui-call-controls', 'office-ui-chat-sidebar', 'office-ui-people-picker', 'office-ui-calendar-view', 'office-ui-calendar-agenda'];
/** Define the team-workspace elements. Idempotent; a no-op without a DOM. */
export declare function registerTeams(): void;
export * from './app/index.js';
