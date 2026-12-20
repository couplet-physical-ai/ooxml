/**
 * Linked web content in a viewer's own view of the deck.
 *
 * A deck can link a picture, fill, background, bullet, table texture, poster,
 * sound, audio, video or model to a web address instead of embedding it. The
 * document model keeps that address as the deck's content: it is saved,
 * collaborated and undone like any other field. Whether the browser may fetch
 * it is a choice each viewer makes for itself (`external-content-policy`), so
 * the gate sits where the model becomes markup: every surface that draws the
 * deck reads it through {@link linkedContentView}, which withholds the
 * addresses until that viewer allows them, and every sound it plays goes
 * through `deck-sound`. Enabling the content redraws; nothing reloads and
 * nothing in the model changes.
 *
 * @module render/options/linked-content
 */
/** Whether `value` is a web address a browser would fetch (`http:` or `https:`). */
export declare function isWebAddress(value: unknown): value is string;
/**
 * `value` (a slide, an element, a list of them, a table style map, ...) with
 * every linked web address a surface would fetch removed. Objects without one
 * are returned as they are, so a surface keeps its identity checks and memos;
 * the rest are shallow copies. Pure: the model itself is never changed.
 */
export declare function withholdLinkedContent<T>(value: T): T;
/**
 * An edit a surface built from what it drew, turned back into model data: every part the edit
 * kept from a {@link withholdLinkedContent} copy is replaced by the model object that copy was
 * made from, links included. Parts the edit rebuilt keep what the edit made. For a surface that
 * commits a whole structure (SmartArt data, chart data) derived from the element it drew.
 */
export declare function restoreLinkedContent<T>(value: T): T;
/** Whether `value` holds a linked web address that {@link withholdLinkedContent} would remove. */
export declare function hasLinkedContent(value: unknown): boolean;
/**
 * What a surface draws: `value` itself once this viewer allows linked content
 * (`resolveExternalContentView`), otherwise {@link withholdLinkedContent}.
 */
export declare function linkedContentView<T>(value: T, allowed: boolean): T;
/**
 * One address as a surface may hand it to the browser: `undefined` for a web address this
 * viewer has not allowed. For a preview that draws a single field (an inspector thumbnail)
 * rather than a whole slide or element.
 */
export declare function linkedContentUrl(url: string | undefined, allowed: boolean): string | undefined;
//# sourceMappingURL=linked-content.d.ts.map