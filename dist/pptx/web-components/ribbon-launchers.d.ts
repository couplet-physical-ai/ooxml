/**
 * Office's dialog launcher: the small corner glyph at the bottom right of a group. The viewer has no
 * modal Font or Paragraph dialogs, so a host maps a group to the nearest real destination (the
 * Properties pane) and names it honestly in the tooltip.
 */
export interface RibbonLauncher {
    label: () => string;
    run: () => void;
}
export type RibbonLaunchers = Readonly<Record<string, RibbonLauncher>>;
export declare const LAUNCHER_CHROME = "group-launcher";
/** Give every launcher-bearing group its corner button (native shells) or `launcher` attribute. */
export declare function syncLaunchers(content: HTMLElement, launchers: RibbonLaunchers): void;
/** Route launcher presses from native buttons and from the shared group's event. */
export declare function listenForLaunchers(content: HTMLElement, launchers: RibbonLaunchers): () => void;
/** Home groups whose Office launcher opens a formatting surface the viewer has as a pane. */
export declare const HOME_LAUNCHER_GROUPS: readonly ['home.font', 'home.paragraph', 'home.drawing'];
export type HomeLauncherGroup = (typeof HOME_LAUNCHER_GROUPS)[number];
/** The Format pane section each Home launcher reveals (see `requestFormatPane`). */
export declare const HOME_LAUNCHER_SECTIONS: {
    readonly 'home.font': 'font';
    readonly 'home.paragraph': 'paragraph';
    readonly 'home.drawing': 'fill';
};
/**
 * One launcher per Home formatting group, all opening the same pane; `run`
 * receives the group so the host can reveal its section.
 */
export declare function homeLaunchers(label: () => string, run: (group: HomeLauncherGroup) => void): RibbonLaunchers;
//# sourceMappingURL=ribbon-launchers.d.ts.map