import type { RibbonGalleryGroupPlacement } from './gallery-placements.js';
export declare const MEDIA_FORMAT_GROUPS: {
    videoFormat: RibbonGalleryGroupPlacement[];
    audioFormat: RibbonGalleryGroupPlacement[];
    playback: ({
        group: "playback.bookmarks";
        labelKey: string;
        label: string;
        contextualStrip: true;
        galleries: never[];
    } | {
        group: "playback.editing";
        labelKey: string;
        label: string;
        contextualStrip: true;
        galleries: never[];
    } | {
        group: "playback.options";
        labelKey: string;
        label: string;
        contextualStrip: true;
        galleries: never[];
    })[];
    smartArtFormat: ({
        group: "smartArtFormat.shapes";
        labelKey: string;
        label: string;
        contextualStrip: true;
        galleries: never[];
        arrange?: undefined;
    } | {
        group: "smartArtFormat.shapeStyles";
        labelKey: string;
        label: string;
        contextualStrip: true;
        galleries: never[];
        arrange?: undefined;
    } | {
        group: "smartArtFormat.wordArtStyles";
        labelKey: string;
        label: string;
        contextualStrip: true;
        galleries: never[];
        arrange?: undefined;
    } | {
        group: "smartArtFormat.arrange";
        labelKey: string;
        label: string;
        arrange: true;
        galleries: never[];
        contextualStrip?: undefined;
    } | {
        arrange?: undefined;
        group: "smartArtFormat.size";
        labelKey: string;
        label: string;
        contextualStrip: true;
        galleries: never[];
    })[];
};
//# sourceMappingURL=media-format-groups.d.ts.map