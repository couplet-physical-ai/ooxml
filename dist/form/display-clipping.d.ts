export interface ScreenshotLabels {
    heading: string;
    close: string;
    cancel: string;
    insert: string;
    x: string;
    y: string;
    width: string;
    height: string;
}
export declare function captureScreenshot(host: HTMLElement | ShadowRoot, clipping?: ScreenshotLabels): Promise<HTMLCanvasElement | undefined>;
export declare function captureScreenshotFile(host: HTMLElement | ShadowRoot, name: string, clipping?: ScreenshotLabels): Promise<File | undefined>;
export interface DisplayRegion {
    x: number;
    y: number;
    width: number;
    height: number;
}
export declare function createDisplayRegionPicker(image: HTMLCanvasElement, labels: Pick<ScreenshotLabels, 'heading' | 'x' | 'y' | 'width' | 'height'>, onChange: (region: DisplayRegion | undefined) => void, minimum?: number): {
    element: HTMLDivElement;
    update: () => void;
};
