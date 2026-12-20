import { type TeamsBlockKind, type TeamsBlockOptions, type TeamsBlockSource } from './block-views.js';
export { TEAMS_BLOCKS, renderTeamsBlock, type TeamsBlockKind, type TeamsBlockOptions, type TeamsBlockSource, } from './block-views.js';
export interface TeamsBlocks {
    /**
     * A stable ref callback for one block: hand it the host element (a framework `ref`), and `null`
     * when the host goes away. The block renders inside the host.
     */
    ref(kind: TeamsBlockKind): (host: HTMLElement | null) => void;
    /** Mounts a block into `host` until the returned function is called. */
    mount(kind: TeamsBlockKind, host: HTMLElement): () => void;
    /** Follows a client or a mounted binding's handle (`null` empties the blocks). */
    setSource(source: TeamsBlockSource | null): void;
    update(options: TeamsBlockOptions): void;
    readonly source: TeamsBlockSource | null;
    destroy(): void;
}
/**
 * The building blocks over one source. Hosts can be handed in before the source exists (a
 * framework ref runs before a sibling `<Teams>` mounts); they render once `setSource` is called.
 */
export declare function createTeamsBlocks(source?: TeamsBlockSource | null, options?: TeamsBlockOptions): TeamsBlocks;
