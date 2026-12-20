import { type PropertyValues } from 'lit';
import { TeamsElement } from './base.js';
export type Presence = 'available' | 'busy' | 'dnd' | 'brb' | 'away' | 'offline';
/**
 * Round avatar with initials and an optional presence badge, like the Teams persona.
 * Attributes: `name`, `color` (default derived from `seed`/`name`), `size` (`sm` | `md` | `lg` |
 * `xl`), `presence` (`available` | `busy` | `dnd` | `brb` | `away` | `offline`, absent = no badge).
 */
export declare class OfficeUiAvatar extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        name: {
            type: StringConstructor;
        };
        seed: {
            type: StringConstructor;
        };
        color: {
            type: StringConstructor;
        };
        size: {
            type: StringConstructor;
            reflect: boolean;
        };
        presence: {
            type: StringConstructor;
            reflect: boolean;
        };
    };
    name: string;
    seed: string;
    color: string;
    size: 'sm' | 'md' | 'lg' | 'xl';
    presence: Presence | '';
    constructor();
    protected willUpdate(changed: PropertyValues<this>): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineAvatar: import("../index.js").Definer;
