import { TeamsElement } from './base.js';
export interface CallTile {
    id: string;
    name: string;
    self?: boolean;
    stream?: MediaStream | null;
    audio?: boolean;
    video?: boolean;
    screen?: boolean;
    hand?: boolean;
    /** `connecting` and `failed` show a status chip; anything else is treated as connected. */
    connection?: string;
}
/**
 * The meeting stage. Property `participants` (`CallTile[]`). Someone sharing their screen is
 * spotlighted with everyone else in a side strip. Your own tile is muted (no echo) and mirrored
 * unless it shows a screen; tiles without video show the avatar. The grid only attaches the
 * streams it is handed; capture and connections belong to the host.
 */
export declare class OfficeUiCallGrid extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        participants: {
            attribute: boolean;
        };
    };
    participants: CallTile[];
    constructor();
    connectedCallback(): void;
    protected hostLabel(): string;
    protected render(): import("lit").TemplateResult<1>;
    private tile;
}
export declare const defineCallGrid: import("../index.js").Definer;
