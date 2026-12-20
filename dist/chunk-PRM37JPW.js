// src/docx/ribbon-tab-api.ts
function panelOf(ribbon, key) {
  return ribbon.querySelector(`[data-ribbon-tab="${key}"]`);
}
function panelsOf(ribbon) {
  return [...ribbon.children].filter(
    (child) => child instanceof HTMLElement && !!child.dataset.ribbonTab
  );
}
function selectedTab(ribbon) {
  return ribbon.selected;
}
function selectTab(ribbon, key) {
  ribbon.selected = key;
}
function setTabHidden(ribbon, key, reason, hidden) {
  ribbon.setTabHidden(key, reason, hidden);
}
var isTabHidden = (panel) => panel.hasAttribute("data-tab-hidden");
function tabButtons(ribbon) {
  return panelsOf(ribbon).flatMap((panel) => {
    let button = ribbon.tabButton(panel.dataset.ribbonTab);
    return button ? [button] : [];
  });
}
function fileButton(ribbon) {
  return ribbon.fileButton();
}

export { fileButton, isTabHidden, panelOf, panelsOf, selectTab, selectedTab, setTabHidden, tabButtons };
