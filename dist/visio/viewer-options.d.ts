import { type OfficeProfile } from '../controls.js';
import { DEFAULT_BEHAVIOUR, readBehaviour, type VisioBehaviour } from './viewer-behaviour.js';
import { VISIO_OPTION_CATEGORIES } from './viewer-options-categories.js';
import type { VisioLocale } from './ribbon-locale.js';
export { VISIO_OPTION_CATEGORIES };
export { DEFAULT_BEHAVIOUR, readBehaviour, type VisioBehaviour };
/** The status bar's look: Visio's product colour ("Colorful") or the neutral suite bar. */
export type StatusBarTheme = 'colorful' | 'neutral';
export declare const isStatusBarTheme: (value: unknown) => value is StatusBarTheme;
/** The Office Theme remembered on this device, if any (storage may be unavailable). */
export declare function readStatusBarTheme(): StatusBarTheme | undefined;
/** Office Theme as Options offers it: the two light looks, or the dark theme. */
export type OfficeThemeChoice = StatusBarTheme | 'dark';
/** The Options dialog element. Built once and appended to the viewer's shadow root. */
export declare function createOptionsDialog(doc: Document): HTMLElement;
/**
 * File > Account and File > Options share one local profile. Edits in either are written to the
 * suite-wide profile store, mirrored into the other and reported through `onProfile`.
 */
export declare class ViewerProfile {
    #private;
    private readonly root;
    private readonly onProfile;
    /** Reads and applies the Office Theme on the viewer element. */
    private readonly theme;
    /** Applies the behaviour Options, now and after each change. */
    private readonly onBehaviour;
    constructor(root: ShadowRoot, onProfile?: (profile: OfficeProfile) => void, 
    /** Reads and applies the Office Theme on the viewer element. */
    theme?: {
        get(): OfficeThemeChoice;
        set(theme: OfficeThemeChoice): void;
    }, 
    /** Applies the behaviour Options, now and after each change. */
    onBehaviour?: (behaviour: VisioBehaviour) => void);
    get profile(): OfficeProfile;
    /**
     * The Trust Center's language and the host's font download decision (`fontDownloadLock`):
     * `undefined` leaves the toggle to the reader, a boolean shows it read-only with that value.
     */
    setTrust(locale: VisioLocale, fontDownloadsLocked: boolean | undefined): void;
    /** Open Visio Options, on General as Visio does. */
    showOptions(category?: string): void;
    wire(): () => void;
}
