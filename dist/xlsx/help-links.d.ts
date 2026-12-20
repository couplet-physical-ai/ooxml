import type { HostHelpLink } from 'ooxml-core/embedding';
/** `url` as an absolute URL when its scheme is allowed, otherwise undefined. */
export declare function safeLinkUrl(url: string, schemes?: readonly string[]): string | undefined;
/** Whether a host link can be followed (a callback, or a URL with an allowed scheme). */
export declare const helpLinkUsable: (link: HostHelpLink | undefined) => boolean;
/** Follows a host link: runs the callback, or opens the URL in a new tab. */
export declare function followHelpLink(doc: Document, link: HostHelpLink | undefined): void;
