import { selectedTab } from './chunk-PRM37JPW.js';
import { tool } from './chunk-MYBHPSZO.js';
import { translate } from './chunk-Z7YCQDRB.js';
import { loadThemePresets } from 'ooxml-core/drawingml';

function designControl(label, icon, menu) {
  let button = tool(label, icon, { type: "documentDesign", menu }, { large: true });
  return button.dataset.design = menu, menu !== "default" && (button.setAttribute("aria-haspopup", "menu"), button.setAttribute("aria-expanded", "false"), button.addEventListener("keydown", (event) => {
    event.key !== "ArrowDown" || button.getAttribute("aria-expanded") === "true" || (event.preventDefault(), button.click());
  })), button;
}
function canEditDesign(core) {
  return !!(!core.loading && core.view?.editable && core.host.canEditOutsideBody() && !core.model.protection?.enforced && !core.viewOptions.customization.forceTrackChanges);
}
function syncDesignControls(core, toolbar) {
  for (let button of toolbar.querySelectorAll("button[data-design]")) {
    let noStore = button.dataset.design === "default" && !core.wordDesignPreferences;
    button.disabled = noStore || !canEditDesign(core);
    let reason = button.disabled ? translate(core.locale, noStore ? "design.noPreferences" : "design.unavailable") : void 0;
    reason ? button.setAttribute("aria-description", reason) : button.removeAttribute("aria-description"), button.title = reason ?? button.getAttribute("aria-label") ?? "";
  }
}
function loadDesignGallery() {
  return Promise.all([import('./design-gallery-IU4F2L4W.js'), loadThemePresets()]);
}
function preloadDesignGallery() {
  loadDesignGallery().catch(() => {
  });
}
async function openDesignMenu(core, menu) {
  let toolbar = core.shell.toolbar, anchor = toolbar?.querySelector(`button[data-design="${menu}"]`);
  if (!toolbar || !anchor || anchor.disabled) return;
  let [{ openDocumentDesign }, presets] = await loadDesignGallery();
  anchor.isConnected && !anchor.disabled && selectedTab(toolbar) === "design" && openDocumentDesign(core, anchor, menu, presets);
}

export { canEditDesign, designControl, loadDesignGallery, openDesignMenu, preloadDesignGallery, syncDesignControls };
