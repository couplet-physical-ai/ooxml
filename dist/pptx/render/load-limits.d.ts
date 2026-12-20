import type { PptxLoadLimitName, PptxLoadLimits } from 'ooxml-core/pptx';
export type { PptxLoadLimits };
/** The `t(key, params)` call {@link pptxLoadErrorMessage} makes; every binding's translator fits it. */
export type LoadLimitTranslate = (key: string, params: {
    readonly actual: string;
    readonly maximum: string;
}) => string;
/** The i18n key of the message for each limit. */
export declare const LOAD_LIMIT_MESSAGE_KEYS: Readonly<Record<PptxLoadLimitName, string>>;
/** A byte count as `512 B`, `12.5 KB` or `3.2 MB` (binary units, at most one decimal). */
export declare function formatLoadLimitBytes(bytes: number): string;
/**
 * The text a binding shows for a failed load: for a load-limit violation, the
 * localized `pptx.viewer.loadLimit.<limit>` message with the observed value
 * (`{{actual}}`) and the limit (`{{maximum}}`); otherwise the error's own message.
 */
export declare function pptxLoadErrorMessage(error: unknown, t: LoadLimitTranslate): string;
//# sourceMappingURL=load-limits.d.ts.map