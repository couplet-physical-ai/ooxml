export interface GradientStopTrackOptions {
    stops: readonly {
        position: number;
        color: string;
    }[];
    selected: number;
    disabled: boolean;
    label: string;
    stopLabel(index: number): string;
    onSelect(index: number): void;
    onMove?(index: number, position: number): void;
    onPreview?(index: number, position: number | undefined): void;
}
/** Native buttons provide keyboard navigation and focus for the shared Office gradient strip. */
export declare function createGradientStopTrack(doc: Document): {
    element: HTMLDivElement;
    update: (options: GradientStopTrackOptions) => void;
    cancel: () => void;
    preview: (stops: GradientStopTrackOptions['stops']) => void;
};
