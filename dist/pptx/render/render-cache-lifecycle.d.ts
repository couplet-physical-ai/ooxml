/**
 * Release module-level image memoisation after a host closes all its documents.
 * This is global to this module instance. Call after disposing every owned
 * stage, when no other viewer sharing this instance needs pending samples.
 * Library-managed async operations may still finish for their caller;
 * their results do not repopulate these caches or notify chart subscribers.
 * Does not revoke host-owned Blob URLs, detach stages or purge browser caches.
 */
export declare function releasePptxRenderCaches(): void;
//# sourceMappingURL=render-cache-lifecycle.d.ts.map