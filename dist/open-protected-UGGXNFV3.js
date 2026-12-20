import { protectCopies } from './chunk-LLGB4QNL.js';
import { translate } from './chunk-Z7YCQDRB.js';
import { loadEditorStrings } from './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import { promptDialog } from './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-5M7LW5LN.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { loadDocument, ENCRYPTED_WARNING, isOoxmlCryptoError, encryptOoxmlPackage } from 'ooxml-core/docx/load';

function encryptWith(password) {
  return (plain) => encryptOoxmlPackage(plain, password);
}
async function openProtected(host, input, limits, locale, signal) {
  await loadEditorStrings(locale);
  let retry = false;
  for (; ; ) {
    signal.throwIfAborted();
    let message = translate(
      locale,
      "Enter the password to open this document. Word will use it to protect saved copies while the document is open."
    ), password = await promptDialog({
      host,
      signal,
      password: true,
      title: translate(locale, "Open"),
      label: translate(locale, "Password"),
      message: retry ? `${translate(locale, "Incorrect password")}
${message}` : message,
      confirmLabel: translate(locale, "Open"),
      cancelLabel: translate(locale, "Cancel")
    });
    if (password === null) throw new DOMException("Open cancelled.", "AbortError");
    try {
      let session = await loadDocument(input, { password, ...limits && { limits } });
      if (signal.throwIfAborted(), !session.encryptedSource) throw new Error("The protected document changed during open.");
      return protectCopies(session, encryptWith(password)), session.model.warnings = session.model.warnings.filter((w) => w !== ENCRYPTED_WARNING), session;
    } catch (error) {
      if (!isOoxmlCryptoError(error) || error.code !== "incorrect-password") throw error;
      retry = true;
    }
  }
}

export { openProtected };
