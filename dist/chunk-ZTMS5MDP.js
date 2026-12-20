import { GOOGLE_FONTS_CSS2_BASE, resolveGoogleFontsCss2Base } from 'ooxml-core/text';

// src/files/recovery-options.ts
var DEFAULT_RECOVERY_OPTIONS = { autoRecover: false, autoRecoverMinutes: 10 };
function recoverMinutes(value, fallback) {
  if (typeof value != "number" && (typeof value != "string" || !value.trim())) return fallback;
  let minutes = Math.round(Number(value));
  return Number.isFinite(minutes) ? Math.min(120, Math.max(1, minutes)) : fallback;
}
function recoveryControls(t) {
  return [
    { kind: "toggle", key: "autoRecover", label: t("Save AutoRecover information") },
    {
      kind: "number",
      key: "autoRecoverMinutes",
      label: t("Minutes between AutoRecover saves"),
      min: 1,
      max: 120,
      indent: true,
      enabledBy: "autoRecover"
    }
  ];
}
function recoveryCategory(t) {
  return {
    id: "save",
    label: t("Save"),
    description: t("Customize how documents are saved."),
    sections: [
      {
        id: "autorecover",
        title: t("AutoRecover"),
        description: t(
          "Keep a recovery copy of unsaved changes on this device. Reopen the same file to restore it."
        ),
        controls: recoveryControls(t)
      }
    ]
  };
}
var FONT_DOWNLOADS_DEFAULT = false;
function effectiveFontDownloads(host, readerAllows) {
  return host !== void 0 ? host : readerAllows ? { baseUrl: GOOGLE_FONTS_CSS2_BASE } : false;
}
function fontDownloadLock(host) {
  return host === void 0 ? void 0 : resolveGoogleFontsCss2Base(host, null, "ooxml") !== null;
}

export { DEFAULT_RECOVERY_OPTIONS, FONT_DOWNLOADS_DEFAULT, effectiveFontDownloads, fontDownloadLock, recoverMinutes, recoveryCategory, recoveryControls };
