/**
 * PowerPoint-style title bar: shared pure logic + Tailwind class tokens.
 *
 * The title bar is the top chrome row above the ribbon (AutoSave toggle,
 * quick-access Save/Undo/Redo, file name + save-location status, centred
 * search box). Every binding (React/Vue/Angular) renders its own thin view
 * from these tokens so the three stay pixel-identical.
 */
/** Lifecycle state of the autosave engine, normalised across bindings. */
export type TitleBarAutosaveState = 'idle' | 'saving' | 'saved' | 'error' | 'disabled';
export interface ResolveTitleBarStatusInput {
    /** Current autosave lifecycle state. */
    autosaveState: TitleBarAutosaveState;
    /** Whether the document has unsaved changes. */
    isDirty: boolean;
    /** Whether the AutoSave toggle is on. */
    autosaveEnabled: boolean;
    /** When autosaveState is 'disabled', the reason code. */
    disabledReason?: string;
}
/**
 * Resolve the i18n key for the save-status text shown next to the file name
 * (PowerPoint shows "Saved to this PC" there).
 */
export declare function resolveTitleBarStatusKey(input: ResolveTitleBarStatusInput): string;
/** Default document name shown when the host supplies no file name. */
export declare const TITLE_BAR_DEFAULT_FILE_KEY = "pptx.titleBar.defaultFileName";
/**
 * @deprecated No binding paints the title bar from these any more: every binding renders
 * `pptx-ui-title-bar`, the shared `office-ui-title-bar` themed from `TITLE_BAR_METRICS`.
 * Kept for compatibility and as the metrics' cross-check (`chrome-metrics.test.ts`).
 */
export declare const TITLE_BAR_CLASSES: {
    /** Outer row container. Hidden on mobile (the compact toolbar covers it). */
    readonly container: 'flex items-center gap-1 h-9 px-2 border-b border-border/60 bg-secondary/80 text-[11px] select-none max-md:hidden';
    /** Small square app mark on the far left. */
    readonly logo: 'flex items-center justify-center w-5 h-5 rounded-sm bg-[#c43e1c] text-white text-[10px] font-bold shrink-0';
    /** Wrapper for the AutoSave label + switch. */
    readonly autosaveGroup: 'flex items-center gap-1.5 pl-1.5 pr-0.5 shrink-0';
    readonly autosaveLabel: 'text-[11px] text-muted-foreground whitespace-nowrap';
    /** Switch track, base classes; combine with on/off variant. */
    readonly toggleTrack: 'relative inline-flex items-center w-7 h-3.5 rounded-full transition-colors cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed';
    readonly toggleTrackOn: 'bg-primary';
    readonly toggleTrackOff: 'bg-muted-foreground/40';
    /** Switch knob, base classes; combine with on/off variant. */
    readonly toggleKnob: 'absolute w-2.5 h-2.5 rounded-full bg-white shadow-sm transition-transform';
    readonly toggleKnobOn: 'translate-x-[15px]';
    readonly toggleKnobOff: 'translate-x-0.5';
    /** Quick-access icon button (Save / Undo / Redo). */
    readonly quickButton: 'p-1 rounded-sm transition-colors hover:bg-accent/60 text-muted-foreground disabled:opacity-40 disabled:cursor-not-allowed active:scale-90 active:opacity-70';
    readonly separator: 'w-px h-4 bg-border/60 mx-1 shrink-0';
    /** File name + status wrapper (centred block in PowerPoint sits left of search). */
    readonly fileGroup: 'flex items-baseline gap-1.5 px-1 min-w-0 shrink';
    readonly fileName: 'text-[12px] font-medium text-foreground whitespace-nowrap overflow-hidden text-ellipsis max-w-[240px]';
    readonly statusDot: 'text-muted-foreground/70';
    readonly statusText: 'text-[11px] text-muted-foreground whitespace-nowrap';
    readonly statusError: 'text-red-400';
    readonly statusSaving: 'text-yellow-500';
    /** Centred search area. */
    readonly searchWrap: 'flex-1 flex justify-center min-w-0 px-2';
    readonly searchBox: 'flex items-center gap-2 w-full max-w-md px-3 py-[3px] rounded-md bg-background/70 border border-border/60 text-muted-foreground hover:bg-background hover:text-foreground focus-within:border-ring transition-colors';
    readonly searchIcon: 'w-3 h-3 shrink-0';
    readonly searchLabel: 'text-[11px] truncate';
    /** Right-hand spacer mirroring the left block so search stays centred. */
    readonly rightSpacer: 'flex items-center justify-end gap-1 shrink-0';
};
/** Ribbon tab-row right-side actions (Record + Share live on the tab row). */
export declare const TAB_ROW_ACTION_CLASSES: {
    readonly record: 'inline-flex items-center gap-1.5 px-2.5 py-1 mr-1 rounded-sm text-[11px] font-medium text-foreground hover:bg-accent/60 transition-colors whitespace-nowrap';
    readonly recordDot: 'w-2 h-2 rounded-full bg-red-600 shrink-0';
};
//# sourceMappingURL=title-bar.d.ts.map