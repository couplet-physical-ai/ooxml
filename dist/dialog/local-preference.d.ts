/** A device preference with a session fallback when browser storage is unavailable. */
export declare function localPreference<T>(key: string, read: (value: unknown) => T): {
    get(): T;
    set(value: T): void;
};
