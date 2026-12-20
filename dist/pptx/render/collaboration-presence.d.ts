/**
 * collaboration-presence.ts: Pure, framework-agnostic logic for the real-time
 * collaboration subsystem (Yjs-backed presence + remote cursors).
 *
 * Everything here is a plain function with no framework / Yjs dependency, so it
 * can be unit-tested in isolation and shared across the React, Vue, and Angular
 * bindings. The bindings own the stateful provider lifecycle (creating the
 * Y.Doc / WebsocketProvider, wiring awareness listeners) and call into these
 * helpers to validate config, sanitise inbound awareness data, and project it
 * into render-ready view-models.
 *
 * Responsibilities:
 *  - Validate the room id and detect mixed-content (ws:// from https) up front.
 *  - Sanitise inbound awareness data (XSS, bounds, colour, avatar, room id).
 *  - Map awareness state into a `RemoteCursor` view-model for rendering.
 *  - Derive the presence list (remote users only, stale entries dropped).
 *  - Deterministic per-user colour assignment + cursor label formatting.
 *
 * This mirrors the React `sanitize.ts` / `usePresenceTracking.ts` helpers and
 * the Angular `collaboration-helpers.ts` (which predates this shared copy).
 */
import type { CollaborationRole } from '../types.js';
/** Connection lifecycle states for the Yjs WebSocket provider. */
export type ConnectionStatus = 'disconnected' | 'connecting' | 'connected' | 'error';
/** Maximum time (ms) to wait for an initial WebSocket connection before giving up. */
export declare const CONNECTION_TIMEOUT_MS = 30000;
/**
 * Grace period (ms) before the first local doc write when the provider has not
 * signalled initial sync. Websocket providers emit 'synced' reliably; webrtc
 * only syncs once a peer is present, so a lone (fresh-room) peer seeds the doc
 * after this delay instead. Gating the first write prevents a late joiner's
 * bootstrap deck from merging into a room whose real content has not arrived.
 */
export declare const INITIAL_SYNC_GRACE_MS = 3000;
/** Heartbeat interval (ms): re-publish presence so peers don't time us out. */
export declare const PRESENCE_HEARTBEAT_MS = 10000;
/** Minimum interval (ms) between outgoing presence broadcasts (rate limiting). */
export declare const BROADCAST_THROTTLE_MS = 50;
/** A single remote collaborator's cursor, in unscaled slide coordinates. */
export interface RemoteCursor {
    /** Stable id for the remote client (awareness clientId or peer id). */
    clientId: number | string;
    /** Display name shown in the label chip. */
    userName: string;
    /** Cursor + chip colour (any CSS colour string). */
    color: string;
    /** Unscaled slide-space X coordinate (px). */
    x: number;
    /** Unscaled slide-space Y coordinate (px). */
    y: number;
    /** Optional ids of elements this user has selected. */
    selectionIds?: string[];
}
/** The shape stored under an awareness `presence` field, before sanitisation. */
export interface RawPresenceData {
    clientId?: unknown;
    userName?: unknown;
    userAvatar?: unknown;
    userColor?: unknown;
    activeSlideIndex?: unknown;
    cursorX?: unknown;
    cursorY?: unknown;
    lastUpdated?: unknown;
    selectedElementId?: unknown;
    role?: unknown;
}
/**
 * Presence data for a remote collaborator, sanitised from the awareness
 * protocol. Returned by {@link sanitizePresence}; coordinates are in unscaled
 * slide pixels, clamped to the supplied canvas bounds.
 */
export interface SanitizedPresence {
    clientId: number;
    userName: string;
    userAvatar?: string;
    userColor: string;
    activeSlideIndex: number;
    cursorX: number;
    cursorY: number;
    lastUpdated: string;
    selectedElementId?: string;
    role?: CollaborationRole;
}
/** Fallback cursor/label colour when none is supplied or it fails validation. */
export declare const DEFAULT_CURSOR_COLOR = "#4c8bf5";
/** Presence entries older than this (ms) are considered stale and dropped. */
export declare const STALE_PRESENCE_MS = 30000;
/** Maximum characters shown in a cursor label before truncation. */
export declare const MAX_LABEL_CHARS = 20;
/**
 * Palette used for deterministic per-user colour assignment. Distinct, legible
 * hues with white-text contrast. Mirrors the React default-colour set.
 */
export declare const CURSOR_PALETTE: readonly string[];
/** True when `roomId` is a safe 1-128 char alphanumeric/`-`/`_` token. */
export declare function isValidRoomId(roomId: string): boolean;
/**
 * Validate a room id, returning it when valid and throwing an `invalid-room`
 * {@link CollaborationStartError} otherwise. Mirrors the React `validateRoomId`.
 */
export declare function validateRoomId(roomId: string): string;
/** Strip HTML tags, trim, and clamp to 64 chars; falls back to `'Anonymous'`. */
export declare function sanitizeUserName(name: unknown): string;
/** Validate a 6-digit hex colour; returns `fallback` when invalid. */
export declare function sanitizeColor(color: unknown, fallback?: string): string;
/** Allow only http(s)/data: avatar URLs; otherwise `undefined`. */
export declare function sanitizeAvatarUrl(url: unknown): string | undefined;
/** Coerce a value to a non-negative integer slide index. */
export declare function sanitizeSlideIndex(value: unknown): number;
/** Clamp a cursor coordinate to `[min - margin, max + margin]`. */
export declare function clampCursorPosition(value: unknown, min: number, max: number): number;
/**
 * Returns true if connecting to `serverUrl` would be blocked as mixed content:
 * an insecure `ws://` socket opened from a secure `https://` page. Browsers
 * exempt loopback hosts (localhost / 127.0.0.1 / [::1]) as potentially
 * trustworthy, so those are allowed.
 *
 * Detecting this up front lets a binding fail fast with a clear `'error'`
 * status instead of waiting out the full connection timeout on a socket the
 * browser will never open. `pageProtocol` defaults to the current page
 * protocol when a DOM is available.
 */
export declare function isMixedContentBlocked(serverUrl: string, pageProtocol?: string | undefined): boolean;
/**
 * Deterministically pick a palette colour for a user. The same `seed` (client
 * id or user name) always maps to the same colour so a peer keeps a stable hue.
 */
export declare function assignUserColor(seed: number | string, palette?: readonly string[]): string;
/**
 * Clamp/format a cursor label so long names don't overflow the chip. When
 * truncating, the result is exactly `maxChars` characters including a trailing
 * `...` ellipsis.
 */
export declare function formatCursorLabel(userName: string, maxChars?: number): string;
/**
 * Sanitise raw awareness presence data into a {@link SanitizedPresence}.
 * Returns `null` when the entry is fundamentally invalid (missing numeric
 * client id).
 */
export declare function sanitizePresence(raw: RawPresenceData, canvasWidth: number, canvasHeight: number): SanitizedPresence | null;
/** True when `lastUpdated` is parseable and within `staleMs` of `now`. */
export declare function isPresenceFresh(lastUpdated: string, now?: number, staleMs?: number): boolean;
/**
 * Derive the remote-presence list from a raw awareness state map. Skips the
 * local client, sanitises each entry, and drops stale entries (older than
 * `staleMs`, evaluated against `now`).
 */
export declare function derivePresenceList(states: Map<number, Record<string, unknown>>, localClientId: number, canvasWidth: number, canvasHeight: number, now?: number, staleMs?: number): SanitizedPresence[];
/**
 * Map a sanitised presence list into the cursor view-model for the overlay,
 * optionally filtering to a single slide (so cursors only show on the slide the
 * local user is viewing). Pass `activeSlideIndex` undefined to show all.
 */
export declare function presenceToCursors(presence: readonly SanitizedPresence[], activeSlideIndex?: number): RemoteCursor[];
/**
 * Map a raw awareness-state map into a `RemoteCursor[]` for the foundational
 * sync path that stores a bare `{ cursor: { x, y }, user: { name, color } }`
 * per client (no full {@link SanitizedPresence} record). Skips the local client
 * and any entry without numeric cursor coordinates. Colours are passed through
 * {@link sanitizeColor}; a missing name falls back to `'Guest'`.
 *
 * Used by the Angular collaboration service and the Vue collaboration
 * composable's cursor projection, which share this flat awareness shape.
 */
export declare function mapAwarenessCursors(states: Map<number, Record<string, unknown>>, localClientId: number): RemoteCursor[];
/**
 * Coerce an unknown awareness value into a string-id array, dropping any
 * non-string entries. Used to validate the `selection` field broadcast by a
 * collaborator before it is rendered as a remote selection.
 */
export declare function asSelectionIds(value: unknown): string[];
//# sourceMappingURL=collaboration-presence.d.ts.map