/** The options a `join` set, so every controller tells them from the prop. */
export declare const JOINED: unique symbol;
/** The options the editor's own Share dialog set. */
export declare const SHARED: unique symbol;
export interface CollaborationMarks {
    [JOINED]?: object;
    [SHARED]?: object;
}
