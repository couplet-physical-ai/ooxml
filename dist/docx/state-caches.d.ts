/**
 * prosemirror-history (the plugins of the last state it recorded a change in) and
 * prosemirror-view (the last state it measured a textblock end in, for arrow keys and Backspace)
 * each keep one editor state in a module variable. Through its plugins that state holds the editor
 * that made them, so a removed editor would live until another one is edited. Recording and
 * measuring a small state of our own moves both caches off it.
 */
export declare function releaseStateCaches(): void;
