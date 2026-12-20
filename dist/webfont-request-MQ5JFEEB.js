import { markWebfontResolved, prefetchLinkId, selectWebfontCandidates, isFontFamilyInstalledLocally, syncGoogleWebfontStylesheet, WEBFONT_TIMEOUT_MS, WEBFONT_PROGRESS_DELAY_MS, settlePrefetchedWebfonts, waitForFaces } from './chunk-47WTSTKU.js';
import './chunk-XGNGEFUC.js';
import { readDeclaredFonts } from 'ooxml-core/opc';
import { matchGoogleWebfontFragments, buildGoogleFontsHref, collectRunFamilies, collectWebfontFaces } from 'ooxml-core/text';

function matchWebfontFragments(candidates, options) {
  return matchGoogleWebfontFragments(candidates, markWebfontResolved, options);
}
function webfontHref(candidates, base, options) {
  return base === null ? null : buildGoogleFontsHref(matchWebfontFragments(candidates, options), base);
}
function prefetchWebfonts(options) {
  let { document: doc, linkId, bytes, base } = options, id = prefetchLinkId(linkId);
  try {
    if (base === null)
      return doc.getElementById(id)?.remove(), null;
    let declared = readDeclaredFonts(bytes), candidates = selectWebfontCandidates(
      declared.families,
      declared.embedded,
      options.isLocallyInstalled ?? isFontFamilyInstalledLocally
    ), href = webfontHref(candidates, base, { lookAlikes: options.lookAlikes }), link = syncGoogleWebfontStylesheet(doc, id, href);
    return link && (link.dataset.pending = "1"), href;
  } catch {
    return null;
  }
}
async function prepareWebfonts(options) {
  let {
    document: doc,
    linkId,
    runs,
    embedded,
    base,
    onProgress,
    timeoutMs = WEBFONT_TIMEOUT_MS,
    progressDelayMs = WEBFONT_PROGRESS_DELAY_MS,
    isLocallyInstalled = isFontFamilyInstalledLocally
  } = options;
  if (settlePrefetchedWebfonts(doc, linkId, base), base === null) return { href: null, families: [], unavailable: [], timedOut: false };
  let candidates = selectWebfontCandidates(
    collectRunFamilies(runs),
    embedded,
    isLocallyInstalled
  ), { faces, unavailable } = collectWebfontFaces(runs, candidates), href = webfontHref(candidates, base), families = [...faces.keys()], link = syncGoogleWebfontStylesheet(doc, linkId, href), fontSet = doc.fonts;
  return !link || families.length === 0 || !fontSet || typeof fontSet.load != "function" ? { href, families, unavailable, timedOut: false } : waitForFaces(link, fontSet, faces, families, {
    href,
    unavailable,
    timeoutMs,
    progressDelayMs,
    ...onProgress ? { onProgress } : {}
  });
}

export { matchWebfontFragments, prefetchWebfonts, prepareWebfonts, webfontHref };
