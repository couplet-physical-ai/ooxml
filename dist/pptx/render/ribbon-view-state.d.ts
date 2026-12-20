export type RibbonViewOption = 'showRulers' | 'showGrid' | 'showGuides' | 'snapToGrid' | 'snapToShape' | 'templateEditing';
export type RibbonViewCommand = 'normal' | 'slideSorter' | 'outline' | 'readingView' | 'slideMaster' | 'selectionPane' | 'eyedropper' | 'zoomToFit';
export interface RibbonViewZoom {
    getPercent(): number;
    setPercent(percent: number): void;
    fit(): void;
}
/** Controlled View tab state. Native viewers own the values and every side effect. */
export interface RibbonViewState {
    editable: boolean;
    showRulers: boolean;
    showGrid: boolean;
    showGuides: boolean;
    snapToGrid: boolean;
    snapToShape: boolean;
    templateEditing: boolean;
    selectionPaneOpen?: boolean;
    eyedropperActive?: boolean;
    /** Hosts without these capabilities hide the control instead of showing a dead one. */
    selectionPaneAvailable?: boolean;
    eyedropperAvailable?: boolean;
    zoomAvailable?: boolean;
    zoom?: RibbonViewZoom | undefined;
    translate?: (key: string) => string;
}
export type RibbonViewIntent = {
    kind: 'command';
    value: RibbonViewCommand;
} | {
    kind: 'option';
    value: RibbonViewOption;
    enabled: boolean;
} | {
    kind: 'guide';
    axis: 'h' | 'v';
};
export declare const VIEW_EDITABLE_COMMANDS: readonly RibbonViewCommand[];
export declare function viewLabel(state: RibbonViewState, key: string, fallback: string): string;
/** Reject malformed programmatic intents and edits the document cannot accept. */
export declare function canRequestView(state: RibbonViewState, intent: RibbonViewIntent): boolean;
//# sourceMappingURL=ribbon-view-state.d.ts.map