/**
 * PowerPoint's "Online Video" insert links a `media` element (`isLinked`,
 * G17) to a web page rather than an audio/video file: `mediaPath` ends up
 * the verbatim URL the author pasted (a YouTube/Vimeo watch page, a share
 * link, or the provider's own `/embed/` URL). A `<video src>` cannot play
 * any of these: the response is an HTML document, not a media stream, so
 * playback fails silently and the slide shows a blank/broken player.
 *
 * `resolveOnlineVideoEmbed` recognises the common web-video hosts and
 * normalises whatever URL form the deck carries into the provider's
 * iframe-embeddable URL, so a binding can render an `<iframe>` instead of a
 * `<video>` for exactly this case and nothing else (a normal linked MP4
 * still plays through `<video>`).
 *
 * @module render/online-video
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** What an online-video URL resolves to: the iframe-embeddable form. */
export interface OnlineVideoEmbed {
    embedUrl: string;
}
/**
 * The `<iframe allow="...">` Permissions Policy value every binding's
 * online-video embed uses, so a provider capability (fullscreen, PiP) reaches
 * all five at once instead of drifting per hand-ported copy.
 */
export declare const ONLINE_VIDEO_IFRAME_ALLOW = "accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; fullscreen";
/**
 * The `<iframe sandbox="...">` value every binding's online-video embed uses.
 * YouTube/Vimeo's own player needs `allow-scripts` (it is a full web app) and
 * `allow-same-origin` (their own origin, never the host page's, so this does
 * not weaken the host); `allow-popups` covers the player's "Share"/"Watch on
 * YouTube" links, and `allow-presentation` its cast button. Deliberately
 * narrower than "no sandbox at all": still blocks top-level navigation and
 * form submission from the embedded page.
 */
export declare const ONLINE_VIDEO_IFRAME_SANDBOX = "allow-scripts allow-same-origin allow-popups allow-presentation";
/**
 * Resolve a linked media URL to an iframe-embeddable web-video URL, or
 * `undefined` when it is not a recognised web-video host (a plain linked
 * media file, which plays through `<video>`/`<audio>` as usual).
 *
 * Only meaningful for LINKED media: an embedded (`r:embed`) video is always
 * a real media file inside the package, never a web page.
 */
export declare function resolveOnlineVideoEmbed(mediaPath: string | undefined, isLinked: boolean | undefined): OnlineVideoEmbed | undefined;
/**
 * Convenience wrapper over {@link resolveOnlineVideoEmbed} for a full
 * `PptxElement`: `undefined` for anything but a linked `media`/`video`
 * element whose URL resolves to a recognised web-video host.
 */
export declare function getOnlineVideoEmbed(element: PptxElement): OnlineVideoEmbed | undefined;
//# sourceMappingURL=online-video.d.ts.map