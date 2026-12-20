/**
 * The workspace's F6 ring: the app bar, the channel or chat list, the channel header, the message
 * list and the composer, in the order Microsoft Teams moves round the window. The walk is the
 * shared region service every Office product uses, so F6 behaves the same here as in the editors.
 */
import { type RegionScope } from '../../region-focus.js';
/**
 * Answers F6 and Shift+F6 on the app shell: moves the keyboard to the next or previous region and
 * says whether it did, so the caller can keep the key from the browser.
 */
export declare function moveTeamsRegion(shell: RegionScope, event: KeyboardEvent): boolean;
