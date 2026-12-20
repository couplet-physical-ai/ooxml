import { type PropertyValues } from 'lit';
import { TeamsElement } from './base.js';
export type CallAction = 'chat' | 'people' | 'hand' | 'camera' | 'mic' | 'screen' | 'leave';
export declare const formatElapsed: (ms: number) => string;
/**
 * The meeting bar: elapsed time on the left, the controls in the middle (Chat, People, Raise
 * hand, Camera, Mic, Share, Leave). Properties: `title`, `startedAt` (epoch ms), `mic`, `camera`,
 * `screen`, `hand`, `panel` (`'chat' | 'people' | ''`), `shareUnavailable`. Emits
 * `office-call-action` `{ action }`.
 */
export declare class OfficeUiCallControls extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        heading: {
            type: StringConstructor;
        };
        startedAt: {
            type: NumberConstructor;
            attribute: string;
        };
        mic: {
            type: BooleanConstructor;
        };
        camera: {
            type: BooleanConstructor;
        };
        screen: {
            type: BooleanConstructor;
        };
        hand: {
            type: BooleanConstructor;
        };
        panel: {
            type: StringConstructor;
        };
        shareUnavailable: {
            type: BooleanConstructor;
            attribute: string;
        };
        now: {
            state: boolean;
        };
    };
    heading: string;
    startedAt: number;
    mic: boolean;
    camera: boolean;
    screen: boolean;
    hand: boolean;
    panel: string;
    shareUnavailable: boolean;
    now: number;
    private timer;
    constructor();
    connectedCallback(): void;
    protected hostLabel(): string;
    disconnectedCallback(): void;
    protected willUpdate(_changed: PropertyValues<this>): void;
    private button;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineCallControls: import("../index.js").Definer;
