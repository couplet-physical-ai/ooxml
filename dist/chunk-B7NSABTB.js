// src/vba/commands.ts
var VBA_PRODUCT_COMMAND = "office-vba-command";
function requestVbaCommand(element, command) {
  element.dispatchEvent(
    new CustomEvent(VBA_PRODUCT_COMMAND, { detail: command, bubbles: true, composed: true })
  );
}

// src/vba/product.ts
var ProductVba = class {
  constructor(element, options) {
    this.element = element;
    this.options = options;
    let signal = this.#events.signal;
    element.addEventListener(
      VBA_PRODUCT_COMMAND,
      (event) => {
        let command = event.detail;
        (command === "macros" || command === "editor" || command === "security") && (event.stopPropagation(), this.open(command));
      },
      { signal }
    ), element.addEventListener(
      "keydown",
      (event) => {
        if (event.defaultPrevented || !event.altKey || event.ctrlKey || event.metaKey || event.shiftKey || event.repeat || !this.enabled)
          return;
        let command = event.key === "F8" ? "macros" : event.key === "F11" ? "editor" : null;
        command && (event.preventDefault(), event.stopPropagation(), this.open(command));
      },
      { capture: true, signal }
    ), typeof MutationObserver < "u" && (this.#observer = new MutationObserver(() => {
      element.hasAttribute("disable-macros") ? this.dispose() : this.mount();
    }), this.#observe());
  }
  element;
  options;
  #source;
  #session;
  #active;
  #draft;
  #generation = 0;
  #savedExtension;
  #extensions = /* @__PURE__ */ new WeakMap();
  #events = new AbortController();
  #observer;
  #observing = false;
  /** Watches `disable-macros` while connected: an observer left on keeps a removed editor alive in some DOMs. */
  #observe() {
    let observe = this.element.isConnected && !this.#events.signal.aborted;
    observe !== this.#observing && (this.#observing = observe, observe ? this.#observer?.observe(this.element, {
      attributes: true,
      attributeFilter: ["disable-macros"]
    }) : this.#observer?.disconnect());
  }
  get enabled() {
    return !this.#events.signal.aborted && this.element.isConnected && !this.element.hasAttribute("disable-macros");
  }
  /** Replacing the document always discards its consent and stops its worker. */
  document(source, showTrust = false) {
    this.dispose(), this.#draft = void 0, this.#savedExtension = void 0, this.#source = source, showTrust && this.mount();
  }
  mount() {
    this.#observe(), this.enabled && (this.#source || this.#draft) && this.#ensure();
  }
  #ensure() {
    this.#observe();
    let options = this.options();
    if (!this.enabled || !options) return Promise.resolve(null);
    let generation = this.#generation, source = this.#source, draft = this.#draft;
    return this.#session ??= (async () => {
      let session;
      try {
        let { VbaDocumentSession } = await import('./session-PPO2HPOU.js');
        if (generation !== this.#generation || !this.enabled) return null;
        if (session = new VbaDocumentSession(options), this.#active = session, source?.suspicious) session.block();
        else if (draft) await session.loadResult(async () => ({ status: "ok", project: draft }));
        else if (source && "read" in source) await session.loadResult(source.read);
        else if (source?.basic) session.bindBasic(source.basic, source.bytes);
        else if (source) {
          let bytes = await source.bytes();
          generation === this.#generation && await session.load(bytes, source.options);
        }
        if (generation === this.#generation && this.enabled) {
          if (draft && session.editedProject !== draft)
            throw new Error("Unable to restore VBA edits.");
          return this.#draft = void 0, session;
        }
      } catch (error) {
        generation === this.#generation && options.onNotice(error instanceof Error ? error.message : String(error));
      }
      return session?.dispose(), null;
    })(), this.#session;
  }
  /** Only an explicit spreadsheet Save As may request an unsigned Basic copy. */
  async chooseBasicCopy() {
    let source = this.#source;
    if (!this.enabled || !source || !("basic" in source) || source.basic !== "spreadsheet") return;
    let session = await this.#ensure();
    if (!session) return;
    let current = () => this.enabled && this.#active === session, selection = await session.chooseBasicCopy();
    if (!current() || selection === false) return false;
    if (selection) return { ...selection, current };
  }
  buttonMacros() {
    return this.enabled ? this.#active?.buttonMacros() : void 0;
  }
  /** A button press never starts a session or queues a run behind a consent prompt. */
  runAssignedMacro(name) {
    return this.enabled && !!this.#active?.runAssignedMacro(name);
  }
  macroShortcut(key) {
    return this.enabled ? this.#active?.macroShortcut(key) : void 0;
  }
  syncWorksheets() {
    this.enabled && this.#active?.syncWorksheets(true);
  }
  /** An editor action alone never opens a session or grants consent. */
  worksheetEvent(action) {
    this.enabled && this.#active?.worksheetEvent(action);
  }
  /** Only an editor's explicit Save or Save As can raise workbook save events.
   * A delayed storage result may never enter another session or revision. */
  async beginWorkbookSave(saveAsUI) {
    let session = this.#active;
    if (!this.enabled || !session || !session.workbookEventsEnabled) return;
    let revision = session.editRevision;
    return await session.workbookEvent({ kind: "BeforeSave", saveAsUI }) ? async (success) => {
      this.enabled && this.#active === session && session.editRevision === revision && await session.workbookEvent({ kind: "AfterSave", success });
    } : false;
  }
  beforeWorkbookClose() {
    return this.enabled && this.#active ? this.#active.workbookEvent({ kind: "BeforeClose" }) : true;
  }
  async open(command) {
    let session = await this.#ensure();
    if (!(!session || session !== this.#active || !this.enabled)) {
      if (this.#source && "basic" in this.#source && this.#source.basic && command !== "security")
        return session.chooseBasic(command);
      command === "macros" ? session.openMacros() : command === "editor" ? session.openEditor() : session.macroSecurity();
    }
  }
  async #savingSession(generation) {
    let session = await (this.#draft && this.enabled ? this.#ensure() : this.#session);
    if (generation !== this.#generation)
      throw new Error("The document changed while saving its VBA project.");
    if (session && session === this.#active && this.enabled) return session;
    if (this.hasProjectChanges)
      throw new Error("Reconnect the editor and enable the VBA editor to save pending VBA edits.");
  }
  async save(input, recovery = false) {
    let generation = this.#generation, revision = this.#active?.editRevision, bytes = await input, session = await this.#savingSession(generation);
    if (!session)
      return recovery || (this.#savedExtension = void 0), bytes;
    if (revision !== void 0 && session.editRevision !== revision)
      throw new Error("The VBA project changed while writing the document.");
    let result = await session.save(bytes, this.#source?.options, recovery);
    if (generation !== this.#generation || !this.enabled)
      throw new Error("The document changed while saving its VBA project.");
    return result.extension && this.#extensions.set(result.bytes, result.extension), recovery || (this.#savedExtension = result.extension), result.bytes;
  }
  /** Concurrent exports may have different container kinds. */
  extensionOf(bytes) {
    return this.#extensions.get(bytes);
  }
  get savedExtension() {
    return this.#savedExtension;
  }
  get hasProjectChanges() {
    return !!this.#draft || this.#active?.hasProjectChanges === true;
  }
  /** A serialization can outlive the VBA write itself, particularly while encrypting.
   * Restoring the same pending draft in a mounted editor preserves its identity. */
  saveCheckpoint() {
    let generation = this.#generation, current = () => this.#draft ?? this.#active?.editedProject, project = current(), revision = project?.editRevision;
    return () => {
      if (generation !== this.#generation || project !== current() || revision !== project?.editRevision)
        throw new Error("The document or its VBA project changed while saving.");
    };
  }
  get removesSignature() {
    return (this.#draft ?? this.#active?.editedProject)?.signaturesWillBeRemoved === true;
  }
  /** Keep the project and revision together across the copy prompt and encryption. */
  binaryProjectEdit(host) {
    let session = this.#active, project = session?.editedProject, revision = session?.editRevision, projectRevision = project?.editRevision;
    if (!(!this.enabled || !session || revision === void 0 || !project || project.host !== host || project.signature.signed || project.hasDetachedWorksheetEdits))
      return {
        project,
        current: () => this.enabled && session === this.#active && session.editedProject === project && session.editRevision === revision && project.editRevision === projectRevision
      };
  }
  async preparePresentationSave(macroEnabled, recovery, extension = "pptm") {
    return (await this.preparePresentationEdit(macroEnabled, recovery, extension))?.vbaProject;
  }
  async preparePresentationEdit(macroEnabled, recovery, extension = "pptm") {
    let generation = this.#generation, session = await this.#savingSession(generation);
    if (!session) return;
    let edit = await session.preparePresentationEdit(macroEnabled, recovery, extension);
    if (generation !== this.#generation || !this.enabled)
      throw new Error("The presentation changed while saving its VBA project.");
    return edit;
  }
  dispose() {
    this.#observe(), this.#generation++, this.#draft = this.#active?.editedProject ?? this.#draft, this.#session = void 0, this.#active?.dispose(), this.#active = void 0;
  }
  destroy() {
    this.#events.abort(), this.#source = void 0, this.dispose(), this.#draft = void 0;
  }
};
function createPresentationVba(host, options) {
  let notices = host.ownerDocument.createElement("div");
  host.setAttribute("data-office-vba", ""), host.prepend(notices);
  let product = new ProductVba(host, () => ({
    ...options,
    product: "powerpoint",
    appName: "Microsoft PowerPoint",
    dialogs: host,
    notices
  })), macroEnabled = false, savedExtension = () => product.savedExtension ?? (macroEnabled ? "pptm" : void 0);
  return {
    document(source) {
      macroEnabled = source?.macroEnabled ?? false, product.document(
        source && {
          bytes: () => source.bytes,
          options: { mainPart: "ppt/presentation.xml" },
          suspicious: source.suspicious ?? false
        },
        macroEnabled || source?.suspicious === true
      );
    },
    async save(serialize) {
      return product.save(serialize(savedExtension() === "pptm" ? "pptm" : "pptx"));
    },
    saveMacroCopy: (bytes) => product.save(bytes),
    savedExtension,
    dispose() {
      product.destroy(), notices.remove(), host.removeAttribute("data-office-vba");
    }
  };
}

export { ProductVba, VBA_PRODUCT_COMMAND, createPresentationVba, requestVbaCommand };
