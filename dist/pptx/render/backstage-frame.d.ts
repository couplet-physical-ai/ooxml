/**
 * Show a binding's File page: it covers its viewer host only, takes focus, keeps Tab inside, and
 * Escape (pressed inside it) calls `onClose`. Keys pressed elsewhere on the page are left alone,
 * as in Word, Excel and Visio. The release returns focus to the control that opened it (the
 * File tab). Every binding calls this once per open and the release once per close.
 */
export declare function activateBackstage(panel: HTMLElement, onClose: () => void): () => void;
//# sourceMappingURL=backstage-frame.d.ts.map