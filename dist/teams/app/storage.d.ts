import { type StorageLike, type TeamsServerConfig } from 'ooxml-core/teams';
/** localStorage that never throws (private windows, blocked cookies, quota). */
export declare const safeStorage: StorageLike;
export interface Identity {
    id: string;
    name: string;
}
export declare function loadIdentity(): Identity | null;
export declare const saveIdentity: (identity: Identity) => void;
export declare function loadConfig(): TeamsServerConfig | null;
export declare const saveConfig: (config: TeamsServerConfig) => void;
