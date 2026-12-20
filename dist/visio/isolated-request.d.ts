/** What a one-request worker says when it runs too long or cannot run. */
export interface IsolatedMessages {
    timeout: string;
    failed: string;
}
/**
 * One request to a worker of its own, which is stopped when it answered or after 20 seconds, so
 * work over a drawing from an unknown source never holds the page.
 */
export declare function requestIsolated<Response>(worker: Worker, request: unknown, messages: IsolatedMessages): Promise<Response>;
