// src/ribbon/add-in-protocol.ts
var ADD_IN_PROTOCOL = "ooxml-office-add-in:1";
var HOST_NAMES = { word: "Word", excel: "Excel", powerpoint: "PowerPoint" }, READ = /* @__PURE__ */ new Set(["Document.Read.User", "Document.ReadAll.User", "Document.ReadWrite.User"]), WRITE = /* @__PURE__ */ new Set(["Document.Write.User", "Document.ReadWrite.User"]);
function bridgeRequest(value) {
  if (!value || typeof value != "object" || !("id" in value) || typeof value.id != "number" || !Number.isSafeInteger(value.id) || value.id < 1 || !("method" in value) || typeof value.method != "string" || value.method.length > 64)
    return;
  let id = value.id, method = value.method;
  if (method === "setSelectedDataAsync")
    return !("value" in value) || typeof value.value != "string" || value.value.length > 32768 ? void 0 : { id, method, value: value.value };
  if (!("value" in value)) return { id, method };
}
function dispatchAddInRequest(request, permissions, selection) {
  switch (request.method) {
    case "getSelectedDataAsync": {
      if (!permissions.some((permission) => READ.has(permission)))
        return { error: "This add-in has no permission to read the selection." };
      let value = selection?.readText();
      return value !== void 0 && value.length <= 32768 ? { value } : { error: "Text selection is unavailable or exceeds the size limit." };
    }
    case "setSelectedDataAsync":
      return permissions.some((permission) => WRITE.has(permission)) ? request.value !== void 0 && selection?.writeText(request.value) ? { value: null } : { error: "The current selection cannot be edited as text." } : { error: "This add-in has no permission to change the selection." };
    default:
      return { error: "This Office.js operation is unsupported." };
  }
}
function isPaneHandshake(event, source) {
  let data = event.data;
  return !!source && event.source === source && event.origin === "null" && event.ports.length === 1 && !!data && typeof data == "object" && "protocol" in data && data.protocol === ADD_IN_PROTOCOL && "kind" in data && data.kind === "connect";
}

export { ADD_IN_PROTOCOL, HOST_NAMES, bridgeRequest, dispatchAddInRequest, isPaneHandshake };
