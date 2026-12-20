import { RecoverDialog } from './chunk-HJEASPVI.js';
import { recoverMinutes, DEFAULT_RECOVERY_OPTIONS } from './chunk-ZTMS5MDP.js';
import { indexedDbRecoveryStore, RecoverySlot, storageRecoveryStore, replaceRecovery } from './chunk-YCUAR3BN.js';
import { createRecoveryScheduler } from './chunk-IKIYZBGE.js';

// src/files/file-recovery.ts
var sameBytes = (a, b) => a.byteLength === b.byteLength && a.every((value, index) => value === b[index]), FileRecovery = class {
  constructor(product, host) {
    this.host = host;
    this.#key = `ooxml.${product}.recoveryOptions`, this.#browserStore = indexedDbRecoveryStore(`ooxml-${product}-recovery`, "files"), this.#options = this.#readOptions();
  }
  host;
  #key;
  #browserStore;
  #scheduler = createRecoveryScheduler({ tick: () => this.#tick() });
  #options;
  #connected = false;
  #file;
  #protected = false;
  #original;
  #dialog;
  #lookup = 0;
  #slot = new RecoverySlot();
  get options() {
    return { ...this.#options };
  }
  get requiresCopy() {
    return this.#protected || this.#file?.protectOriginal === true;
  }
  /** The content now open cannot stand in for the original file: keep it, until another opens. */
  protect() {
    this.#protected = true;
  }
  apply(values, changed) {
    if (!(!changed.includes("autoRecover") && !changed.includes("autoRecoverMinutes"))) {
      this.#setOptions({
        autoRecover: values.autoRecover === true,
        autoRecoverMinutes: recoverMinutes(
          values.autoRecoverMinutes,
          this.#options.autoRecoverMinutes
        )
      });
      try {
        this.host.element.ownerDocument.defaultView?.localStorage.setItem(
          this.#key,
          JSON.stringify(this.#options)
        );
      } catch {
      }
      this.host.element.ownerDocument.dispatchEvent(
        new CustomEvent(this.#key, { detail: this.#options })
      );
    }
  }
  connect() {
    if (this.#connected) return;
    this.#connected = true;
    let doc = this.host.element.ownerDocument;
    doc.addEventListener("visibilitychange", this.#hidden), doc.addEventListener(this.#key, this.#settingsChanged), doc.defaultView?.addEventListener("storage", this.#storageChanged), this.#schedule(), this.#check();
  }
  disconnect() {
    this.#connected = false, this.#scheduler.clear(), ++this.#lookup, this.#dialog?.close();
    let doc = this.host.element.ownerDocument;
    doc.removeEventListener("visibilitychange", this.#hidden), doc.removeEventListener(this.#key, this.#settingsChanged), doc.defaultView?.removeEventListener("storage", this.#storageChanged);
  }
  reset() {
    this.#slot = new RecoverySlot(), this.#protected = false, this.#file = void 0, this.#original = void 0, ++this.#lookup, this.#dialog?.close();
  }
  opened({ original, ...file }, restored) {
    if (this.reset(), this.#file = file, restored) {
      restored.requiresCopy && (file.protectOriginal = true), this.#slot.accept(restored);
      return;
    }
    this.#original = original, this.#check();
  }
  saved() {
    this.saveAcknowledgement()();
  }
  /** Capture the open file before an explicit save that may take time. */
  saveAcknowledgement() {
    let file = this.#file, store = this.#store(), slot = this.#slot;
    return (name) => {
      !file || file !== this.#file || (++this.#lookup, this.#dialog?.close(), name && name !== file.name && (this.#file = { ...file, name }, this.#slot = new RecoverySlot()), store && this.#scheduler.run(() => slot.replace(store, file.name)).catch(() => {
      }));
    };
  }
  #readOptions() {
    try {
      let storage = this.host.element.ownerDocument.defaultView?.localStorage, values = JSON.parse(storage?.getItem(this.#key) ?? "null");
      if (values && typeof values == "object" && "autoRecover" in values && "autoRecoverMinutes" in values)
        return {
          autoRecover: values.autoRecover === !0,
          autoRecoverMinutes: recoverMinutes(
            values.autoRecoverMinutes,
            DEFAULT_RECOVERY_OPTIONS.autoRecoverMinutes
          )
        };
    } catch {
    }
    return { ...DEFAULT_RECOVERY_OPTIONS };
  }
  #setOptions(options) {
    this.#options.autoRecover === options.autoRecover && this.#options.autoRecoverMinutes === options.autoRecoverMinutes || (this.#options = { ...options }, this.#schedule());
  }
  #settingsChanged = (event) => {
    event instanceof CustomEvent && event.detail && this.#setOptions(event.detail);
  };
  #storageChanged = (event) => {
    (event.key === null || event.key === this.#key) && this.#setOptions(this.#readOptions());
  };
  #store() {
    return storageRecoveryStore(this.host.storage()) ?? this.#browserStore;
  }
  #hidden = () => {
    this.host.element.ownerDocument.visibilityState === "hidden" && this.#write();
  };
  #schedule() {
    this.#scheduler.clear(), this.#connected && this.#options.autoRecover && this.#scheduler.arm(this.#options.autoRecoverMinutes * 6e4);
  }
  #tick() {
    this.#schedule(), this.#write();
  }
  async #write() {
    let ready = () => this.#connected && this.#options.autoRecover && this.host.canRecover() && this.host.dirty();
    if (!(!this.#file || !ready()))
      try {
        await this.#scheduler.run(async () => {
          let file = this.#file, store = this.#store(), lookup = this.#lookup;
          if (!file || !store || !ready()) return;
          let bytes = await this.host.snapshot();
          bytes && lookup === this.#lookup && ready() && await this.#slot.replace(store, file.name, {
            name: file.name,
            bytes,
            savedAt: Date.now(),
            ...this.requiresCopy || this.host.requiresCopy?.() ? { requiresCopy: !0 } : {}
          });
        });
      } catch {
      }
  }
  #check() {
    let original = this.#original;
    !this.#connected || !this.#file || !original || (this.#original = void 0, this.#offer(this.#file, original).catch(() => {
    }));
  }
  async #offer(file, original) {
    let store = this.#store(), lookup = ++this.#lookup, current = () => lookup === this.#lookup && this.host.canRecover() && !this.host.dirty();
    if (!store || !this.host.canRecover()) return;
    let entry = await this.#scheduler.run(() => store.get(file.name)), root = this.host.element.shadowRoot;
    if (!(!entry || lookup !== this.#lookup)) {
      if (sameBytes(original, entry.bytes)) {
        this.#slot.accept(entry);
        return;
      }
      !current() || !root || (this.#dialog ??= new RecoverDialog(
        root,
        this.host.report,
        this.host.locale,
        this.host.t,
        "Recover unsaved changes",
        "Restored {name}. Save to keep your changes."
      ), this.#dialog.show({
        name: file.name,
        savedAt: entry.savedAt,
        restore: async () => {
          if (!current())
            throw new Error(this.host.t("Reopen the file to restore the recovery copy."));
          await file.restore(entry.bytes, entry);
        },
        discard: async () => {
          if (!await this.#scheduler.run(
            () => current() ? replaceRecovery(store, file.name, entry) : Promise.resolve(false)
          ))
            throw new Error(this.host.t("Reopen the file to restore the recovery copy."));
        }
      }));
    }
  }
};

// src/chrome/status-layout.ts
function statusLayout(width) {
  return width > 0 ? {
    words: width >= 440,
    language: width >= 640,
    views: width >= 480,
    compactPage: width < 520,
    stats: width >= 760 ? 1 / 0 : width >= 560 ? 2 : width >= 440 ? 1 : 0
  } : { words: true, language: true, views: true, compactPage: false, stats: 1 / 0 };
}
function watchStatusWidth(element, onChange) {
  if (typeof ResizeObserver > "u") return () => {
  };
  let last = -1, observer = new ResizeObserver(() => {
    let width = element.clientWidth;
    width !== last && (last = width, onChange(width));
  });
  return observer.observe(element), () => observer.disconnect();
}
function compactPageText(text) {
  let numbers = text.match(/\d+/g);
  return numbers && numbers.length === 2 ? numbers.join("/") : text;
}

export { FileRecovery, compactPageText, statusLayout, watchStatusWidth };
