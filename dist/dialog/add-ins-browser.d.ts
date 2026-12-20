import { nothing, type TemplateResult } from 'lit';
import type { OfficeAddInOffer } from '../ribbon/add-in-settings.js';
import type { AddInSession } from './add-ins-session.js';
export declare const ADD_IN_PIVOTS: readonly ['My Add-ins', 'Admin Managed', 'Store'];
export type Pivot = (typeof ADD_IN_PIVOTS)[number];
interface AddInBrowserOptions {
    session: AddInSession;
    pivot: Pivot;
    query: string;
    busy: boolean;
    error: string;
    alert: TemplateResult;
    marketplace: unknown;
    select: (pivot: Pivot) => void;
    key: (event: KeyboardEvent, pivots: readonly Pivot[]) => void;
    search: (event: InputEvent) => void;
    pick: () => void;
    upload: (event: Event) => void;
    open: (run: () => void) => void;
    change: (run: () => void | Promise<void>) => void;
    read: (run: OfficeAddInOffer['read']) => void;
}
export declare function renderAddInBrowser(options: AddInBrowserOptions): TemplateResult<1>;
export declare function renderMarketplaceForm(session: AddInSession, busy: boolean, resolve: (event: SubmitEvent) => void): typeof nothing | TemplateResult<1>;
export {};
