/**
 * secure-random.ts: cryptographically strong random-id helpers shared by
 * every binding.
 *
 * `crypto.randomUUID()` is used whenever it is available (all modern
 * browsers, Node, and Bun in a secure context). The fallback path never
 * touches `Math.random()`, a predictable PRNG unsuitable for session
 * nonces, room codes, or field GUIDs; it sources its randomness from
 * `crypto.getRandomValues`, which has near-universal support (older than
 * `randomUUID` itself), so it is a safe baseline even on older runtimes.
 */
/**
 * Generate a v4 UUID (`xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx`). Prefers
 * `crypto.randomUUID()`; falls back to a `crypto.getRandomValues`-backed v4
 * UUID when it is unavailable.
 */
export declare function secureRandomUuid(): string;
/**
 * Generate a cryptographically strong base-36 token of `length` characters,
 * a drop-in replacement for the common (insecure) `Math.random().toString(36).
 * slice(2, 2 + length)` idiom used for short ids / room codes.
 */
export declare function secureRandomToken(length?: number): string;
//# sourceMappingURL=secure-random.d.ts.map