/**
 * Office File > Account: the local display profile (name and avatar colour) shared by the suite.
 * Moved from pptx-viewer `render/account.ts`. The profile is cosmetic and local: it is stored on
 * this device only and never sent anywhere, except as the collaborator identity a product passes
 * to a live session the user starts.
 */
export interface OfficeProfile {
    displayName: string;
    /** CSS colour of the avatar bubble, e.g. `'#c2431f'`. */
    avatarColor: string;
    /** Character(s) in the avatar bubble; derived from `displayName` when omitted. */
    initial?: string;
}
export declare const DEFAULT_OFFICE_PROFILE: OfficeProfile;
/** Suggested avatar colours (indigo, vermilion, cyan, green, amber, pink, slate). */
export declare const OFFICE_AVATAR_SWATCHES: readonly string[];
/** One key for the whole suite, so Word, PowerPoint, Excel and Visio on one origin share it. */
export declare const OFFICE_PROFILE_STORAGE_KEY = "ooxml-office-profile";
export type OfficeProfileChangeEvent = CustomEvent<{
    profile: OfficeProfile;
}>;
/** Validate untrusted stored data into a profile. */
export declare function sanitizeOfficeProfile(raw: unknown): OfficeProfile;
/** The avatar bubble text: explicit initial, else initials of the name, else `?`. */
export declare function profileInitials(profile: OfficeProfile): string;
type StorageLike = Pick<Storage, 'getItem' | 'setItem' | 'removeItem'>;
/** Read the stored profile; the default when storage is unavailable, empty or corrupt. */
export declare function readOfficeProfile(storage?: StorageLike | undefined, key?: string): OfficeProfile;
/** Persist the profile on this device. Silently does nothing when storage is unavailable. */
export declare function writeOfficeProfile(profile: OfficeProfile, storage?: StorageLike | undefined, key?: string): void;
/** Forget the stored profile. */
export declare function clearOfficeProfile(storage?: StorageLike | undefined, key?: string): void;
export {};
