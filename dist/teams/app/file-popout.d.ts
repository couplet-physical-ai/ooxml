import type { OpenFileDetail } from './teams-app.js';
/** A separate tab runs the same UI bundle and reuses the native content renderer. */
export declare function filePopoutUrl(detail: OpenFileDetail, pageUrl: string): string | null;
export declare function filePopoutDetail(pageUrl: string): OpenFileDetail | null;
