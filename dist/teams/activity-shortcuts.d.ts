declare const ACTIVITY_KEYS: {
    readonly unread: 'u';
    readonly mentions: 'm';
    readonly readAll: 'k';
};
type ActivityShortcut = keyof typeof ACTIVITY_KEYS;
export declare const COMPOSE_SHORTCUT_LABEL = "Alt+Shift+R";
type WorkspaceShortcut = 'search' | 'compose';
export declare function activityShortcutLabel(action: ActivityShortcut): string;
/** Only global message search can leave a text field. */
export declare function allowsTeamsShortcut(event: KeyboardEvent, shortcut?: WorkspaceShortcut): boolean;
export declare function activityShortcut(event: KeyboardEvent): ActivityShortcut | undefined;
export {};
