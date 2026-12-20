import { TeamsElement } from './base.js';
/**
 * The pre-join screen: a camera preview and the audio/video switches, then "Join now".
 * Properties: `heading`, `name` (you), `preview` (a `MediaStream` or null), `audio`, `video`,
 * `busy` (joining). Events: `office-prejoin-change` `{ audio?, video? }`, `office-prejoin-join`
 * and `office-prejoin-cancel`.
 */
export declare class OfficeUiPrejoin extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        heading: {
            type: StringConstructor;
        };
        name: {
            type: StringConstructor;
        };
        preview: {
            attribute: boolean;
        };
        audio: {
            type: BooleanConstructor;
        };
        video: {
            type: BooleanConstructor;
        };
        busy: {
            type: BooleanConstructor;
        };
    };
    heading: string;
    name: string;
    preview: MediaStream | null;
    audio: boolean;
    video: boolean;
    busy: boolean;
    constructor();
    private toggle;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const definePrejoin: import("../index.js").Definer;
