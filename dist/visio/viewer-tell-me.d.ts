/** Visio's "Tell me what you want to do" box (the shared `office-ui-command-search`). */
export declare function createTellMe(doc: Document): HTMLElement;
/**
 * Why a command is unavailable, without the command name its tooltip starts with: Tell me shows
 * the reason under the name already.
 */
export declare function tellMeReason(label: string, title: string | null): string;
/**
 * The command list refreshes on focus, so enabled states always match the ribbon. `complete`
 * first builds the tabs nobody has opened yet (the ribbon builds a panel on first show), so the
 * list holds every command.
 */
export declare function wireTellMe(root: ShadowRoot, complete?: () => void): () => void;
