import { OfficeElement } from '../base.js';
/**
 * One collaborator as the avatar stack needs it. This is a deliberately minimal structural
 * view of an awareness entry (identity, colour, activity); core's `collab` awareness model
 * satisfies it, and `participantsFromAwareness` adapts raw `{ user }` awareness states.
 */
export interface PresenceParticipant {
    id: string;
    name: string;
    /** CSS colour of the participant's cursor and avatar ring. */
    color?: string;
    status?: 'active' | 'idle' | 'away';
    /** The local user: sorted first and labelled "(you)". */
    self?: boolean;
}
export type OfficePresenceSelectEvent = CustomEvent<{
    id: string;
}>;
/** Adapt awareness-like states (`{ clientId?, user: { id?, name, color? } }`) to participants. */
export declare function participantsFromAwareness(states: Iterable<{
    clientId?: string | number;
    user?: Partial<PresenceParticipant>;
} | undefined>, selfId?: string): PresenceParticipant[];
export declare const initialsOf: (name: string) => string;
/**
 * Presence avatar stack. `participants` property (array of `PresenceParticipant`), `max`
 * attribute (visible avatars, default 4; the rest collapse into a "+N" chip). `role="list"`
 * with one button per person (accessible name = name, status and "(you)"); activating one emits
 * `office-presence-select` `{ id }` so the host can follow that user. Rendering carries no
 * identity beyond what the host passes in.
 */
export declare class OfficeUiPresence extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        max: {
            type: StringConstructor;
        };
        label: {
            type: StringConstructor;
        };
    };
    max: string | null;
    label: string | null;
    private people;
    constructor();
    get participants(): PresenceParticipant[];
    set participants(next: PresenceParticipant[]);
    private get visible();
    protected willUpdate(): void;
    private person;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const definePresence: import("../index.js").Definer;
