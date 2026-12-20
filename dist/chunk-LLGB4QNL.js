// src/docx/protected-copies.ts
var protectors = /* @__PURE__ */ new WeakMap(), formats = /* @__PURE__ */ new WeakMap();
function protectCopies(document, encrypt) {
  protectors.set(document, encrypt);
}
function keepProtection(from, to) {
  let encrypt = protectors.get(from);
  !from.encryptedSource || !encrypt || (to.encryptedSource = true, protectors.set(to, encrypt));
}
function protectedExtension(bytes) {
  return formats.get(bytes);
}
async function protectWordCopy(document, plain) {
  let encrypt = protectors.get(document);
  if (!encrypt)
    throw new Error("Reopen the protected document with its password before saving a copy.");
  let { officePackageExtension } = await import('ooxml-core/opc/vba'), extension = await officePackageExtension(plain);
  if (!extension || !/^do[ct][xm]$/u.test(extension))
    throw new Error("The protected copy has no recognized Word format.");
  let bytes = await encrypt(plain);
  return formats.set(bytes, extension), bytes;
}

export { keepProtection, protectCopies, protectWordCopy, protectedExtension };
