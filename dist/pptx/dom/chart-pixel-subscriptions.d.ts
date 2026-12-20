/** A chart's global sampler subscription must end when its DOM owner is retired. */
export declare function subscribeChartPixelRepaint(container: HTMLElement, repaint: (container: HTMLElement) => void): void;
/** Retire subscriptions on a chart root or all chart descendants of a stage/host. */
export declare function disposeChartPixelSubscriptions(root: Element): void;
/** Presentation builds replace children while retaining the animated wrapper. */
export declare function adoptChartPixelSubscription(from: Element, to: HTMLElement): void;
//# sourceMappingURL=chart-pixel-subscriptions.d.ts.map