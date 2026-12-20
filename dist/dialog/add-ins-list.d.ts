import { type TemplateResult } from 'lit';
import type { OfficeAddInOffer } from '../ribbon/add-in-settings.js';
import type { Pivot } from './add-ins-browser.js';
import type { AddInSession } from './add-ins-session.js';
export declare const LOCAL_INSTALL_REASON_ID = "upload-unavailable";
interface ListOptions {
    session: AddInSession;
    pivot: Pivot;
    query: string;
    busy: boolean;
    open: (tab: () => void) => void;
    change: (action: () => void | Promise<void>) => void;
    read: (source: OfficeAddInOffer['read']) => void;
}
export declare function renderAddInList({ session, pivot, query, busy, open, change, read }: ListOptions): TemplateResult<1>;
export {};
