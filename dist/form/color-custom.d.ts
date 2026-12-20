import { OfficeElement } from '../base.js';
/** Detail of `office-color-change`: the colour as lower-case `#rrggbb`. */
export interface OfficeColorChange {
    color: string;
}
export type OfficeColorChangeEvent = CustomEvent<OfficeColorChange>;
type Channel = 'red' | 'green' | 'blue' | 'hue' | 'sat' | 'lum';
/**
 * `<office-ui-color-custom>`: the Custom tab of Office's Colors dialog. A hue (across) and
 * saturation (up) square, a luminance slider, Hex, Red/Green/Blue and Hue/Sat/Lum fields (0-255,
 * as Office shows them) that follow each other, and New over Current swatches. `value` is the
 * colour (`#rrggbb`); `current` the colour being replaced. Every change emits
 * `office-color-change` `{ color }`. The square and the slider take the arrow keys (Shift moves
 * in larger steps), Home and End. The element is only the body: a product puts it in its dialog.
 */
export declare class OfficeUiColorCustom extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        value: {
            type: StringConstructor;
            noAccessor: boolean;
        };
        current: {
            type: StringConstructor;
        };
        label: {
            type: StringConstructor;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        hsl: {
            state: boolean;
        };
        typed: {
            state: boolean;
        };
        bad: {
            state: boolean;
        };
    };
    current: string | null;
    label: string | null;
    disabled: boolean;
    /** Kept beside the colour so grey keeps its hue and black its saturation while dragging. */
    hsl: {
        h: number;
        s: number;
        l: number;
    };
    /** A hex being typed that is not a colour yet. */
    typed: string | null;
    /** A channel field holding something outside 0-255. */
    bad: Channel | null;
    constructor();
    get value(): string;
    set value(next: string | null);
    private set;
    private fromSquare;
    private fromSlider;
    private drag;
    private squareKey;
    private sliderKey;
    private channels;
    private onChannel;
    private onHex;
    /** Whether the fields hold a colour (a half-typed hex or an out-of-range channel does not). */
    get valid(): boolean;
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineColorCustom: import("../index.js").Definer;
export {};
