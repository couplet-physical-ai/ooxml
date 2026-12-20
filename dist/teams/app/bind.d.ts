import type { TeamsServerConfig, TeamsState } from 'ooxml-core/teams';
import { type BindingContract, type MountedBinding } from '../../bindings/index.js';
import type { DefaultRules } from '../../bindings/defaults/index.js';
import { type FileOpeners, type FileUploader, type OpenFileDetail, type TeamsApp } from './teams-app.js';
import type { FileEmbeds } from './content-preview.js';
import { type TeamsHandle } from './handle.js';
import type { TeamsClientChangeDetail, TeamsErrorDetail, TeamsStatusDetail } from './lifecycle.js';
/** Session events of servers that require accounts. */
export interface TeamsSessionDetail {
    userId: string;
    expiresAt?: number;
}
export interface TeamsProps {
    /** Shared-state room: 1-128 alphanumeric, `-` or `_`. Default `demo`. */
    workspaceId?: string;
    userName?: string;
    /** Stable id for authorship. Defaults to one remembered in this browser. */
    userId?: string;
    /** Display language: a BCP 47 tag such as `de` or `zh-CN`. English, German, Spanish, French and Simplified Chinese ship; empty or unknown means English. */
    locale?: string;
    /**
     * The host's theme; `auto` follows the page. It wins over the theme the person saved in the
     * settings, which applies again once this is `undefined`.
     */
    theme?: 'light' | 'dark' | 'auto' | undefined;
    /** Server settings. Omit to use the settings dialog or local mode. */
    config?: TeamsServerConfig | null;
    uploadFile?: FileUploader;
    openers?: FileOpeners;
    embeds?: FileEmbeds;
    onReady?: (detail: {
        user: {
            id: string;
            name: string;
        };
    }) => void;
    /** Cancel the event (`preventDefault`) to take over opening a file. */
    onOpenFile?: (detail: OpenFileDetail, event: CustomEvent<OpenFileDetail>) => void;
    onConfigChange?: (detail: {
        config: TeamsServerConfig;
    }) => void;
    /** A client started (workspace, user or server changed) or stopped: `{ client }`. */
    onClientChange?: (detail: TeamsClientChangeDetail) => void;
    /** The connection status changed: `{ status, mode }`. */
    onStatusChange?: (detail: TeamsStatusDetail) => void;
    /** A client could not start, or its connection failed: `{ kind, error }`. */
    onError?: (detail: TeamsErrorDetail) => void;
    /** Someone signed in on a server that requires accounts. */
    onSignedIn?: (detail: TeamsSessionDetail) => void;
    /** The person signed out. */
    onSignedOut?: (detail: TeamsSessionDetail) => void;
    /** The server ended the session (expired or revoked); the sign-in screen is back. */
    onSessionEnded?: (detail: TeamsSessionDetail) => void;
}
type TeamsEventName = 'teams-ready' | 'teams-open-file' | 'teams-config-change' | 'teams-client-change' | 'teams-status-change' | 'teams-error' | 'teams-signed-in' | 'teams-signed-out' | 'teams-session-ended';
type TeamsOption = 'onReady' | 'onOpenFile' | 'onConfigChange' | 'onClientChange' | 'onStatusChange' | 'onError' | 'onSignedIn' | 'onSignedOut' | 'onSessionEnded';
type TeamsPropKey = 'workspaceId' | 'userName' | 'userId' | 'locale' | 'theme' | 'config' | 'uploadFile' | 'openers' | 'embeds';
/** The props, events and handle of every Teams binding. */
export declare const TEAMS_CONTRACT: BindingContract<TeamsApp, Pick<TeamsProps, TeamsPropKey>, TeamsHandle, TeamsEventName, TeamsOption, TeamsState | null>;
/**
 * How Teams takes the defaults of an `OfficeDefaultsProvider`: the locale and the theme. It has no
 * colour option, so the provider's `themeColors` are ignored. Without a theme from the provider
 * or the host, the person's saved theme applies (no `rest` value).
 */
export declare const TEAMS_DEFAULT_RULES: DefaultRules;
/** Push props onto the element. Only changed values are written, so frameworks can call it freely. */
export declare function applyTeamsProps(el: TeamsApp, props: TeamsProps, prev?: TeamsProps): void;
/** Subscribe to the element's events; the latest handlers are read through `get`. */
export declare function listenTeamsEvents(el: TeamsApp, get: () => TeamsProps): () => void;
/** The props of `<teams-app>` plus the class list of its host element. */
export type TeamsElementProps = TeamsProps & {
    className?: string | undefined;
};
/**
 * Copies the defined, shared props out of a framework's props/instance object. `undefined` means
 * "not provided"; `config` keeps an explicit `null`. Handlers are not copied: events go through
 * the `get` callback of `bindTeams`.
 */
export declare function pickTeamsProps(source: {
    [K in TeamsPropKey]?: TeamsProps[K] | undefined;
} & {
    className?: string | undefined;
}): TeamsElementProps;
export interface TeamsBinding {
    /** Apply props; only values that changed since the last call are written. */
    update(next: TeamsElementProps): void;
    /** Stop listening for events. The element is left to the framework that owns it. */
    destroy(): void;
}
/**
 * Wires `el` to a framework's props: `update` pushes changed props (and the host class), and the
 * element's events call the handlers returned by `get` at event time.
 */
export declare function bindTeams(el: TeamsApp, get: () => TeamsElementProps): TeamsBinding;
/** What `mountTeamsElement` returns: the binding (`update`, `destroy`) and the handle members. */
export interface MountedTeamsElement extends MountedBinding<TeamsElementProps>, TeamsHandle {
}
/**
 * Creates `<teams-app>` inside `host`, binds it to `options` and returns the binding with the
 * handle. The React, Vue and Solid components are generated from it with the shared
 * `ooxml-ui/bindings` factories; `mountTeams` in the vanilla package is the same function.
 */
export declare function mountTeamsElement(host: HTMLElement, options?: TeamsElementProps): MountedTeamsElement;
export {};
