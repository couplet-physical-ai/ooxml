/**
 * Reports user input on a document, at most once per `throttleMs`, so the client can reset idleness
 * without handling every pointer move. Returns the function that stops listening.
 */
export declare function watchActivity(target: Pick<Document, 'addEventListener' | 'removeEventListener'>, onActivity: () => void, throttleMs?: number, now?: () => number): () => void;
