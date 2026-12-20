/** The type of hyperlink target. */
export type HyperlinkTargetType = 'url' | 'email' | 'slide' | 'file' | 'action';
/** Supported action verbs for action hyperlinks. */
export type HyperlinkActionVerb = 'nextSlide' | 'prevSlide' | 'firstSlide' | 'lastSlide' | 'endShow';
/** Data model for the hyperlink editor dialog. */
export interface HyperlinkEditData {
    targetType: HyperlinkTargetType;
    url: string;
    tooltip: string;
    emailAddress: string;
    emailSubject: string;
    slideNumber: number;
    filePath: string;
    actionVerb: HyperlinkActionVerb;
}
export declare const HYPERLINK_ACTION_VERB_MAP: Record<string, HyperlinkActionVerb>;
export declare const HYPERLINK_ACTION_VERB_TO_PPACTION: Record<HyperlinkActionVerb, string>;
export declare function detectHyperlinkTargetType(url: string | undefined, action: string | undefined): HyperlinkTargetType;
export declare function parseHyperlinkEmailUrl(url: string): {
    address: string;
    subject: string;
};
export declare function parseHyperlinkSlideNumber(url: string | undefined, action: string | undefined): number;
/** Resolve hyperlink edit data to a URL string and optional action for the element. */
export declare function resolveHyperlinkEditResult(data: HyperlinkEditData): {
    url: string;
    action?: string;
    tooltip?: string;
};
/**
 * The editor values for an element's current link, detected the way the hyperlink dialog seeds
 * its fields from it. A host-rendered editor starts from this and passes the edited value back.
 */
export declare function hyperlinkEditDataFromAction(actionClick: {
    url?: string;
    action?: string;
    tooltip?: string;
} | undefined): HyperlinkEditData | null;
/** The `actionClick` for edited values, or why it may not be stored. */
export type HyperlinkEditPatch = {
    ok: true;
    actionClick: {
        url?: string;
        action?: string;
        tooltip?: string;
    };
} | {
    ok: false;
    code: 'unsafe-url';
};
/**
 * The `actionClick` an element stores for edited values. Unsafe URL schemes (javascript:, data:,
 * vbscript:, mhtml:) are refused before they reach the element; the `action` target type carries
 * its verb in `action` and no URL.
 */
export declare function hyperlinkEditPatch(data: HyperlinkEditData): HyperlinkEditPatch;
//# sourceMappingURL=hyperlink-edit-data.d.ts.map