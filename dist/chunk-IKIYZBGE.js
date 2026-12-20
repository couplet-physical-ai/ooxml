import { FILE_RIBBON_TAB, sameRenderer, sameRegionContext, hostBackstagePageId, acceptedHostBackstagePages, placeHostBackstagePages, hostBackstageItemId, hostBackstageRegionId } from 'ooxml-core/embedding';

// src/recovery-scheduler.ts
function createRecoveryScheduler(options) {
  let timers = options.timers ?? {
    set: (handler, ms) => setTimeout(handler, ms),
    clear: (id) => clearTimeout(id)
  }, timer, armed = false, epoch = 0, disposed = false, inFlight, clear = () => {
    ++epoch, armed && timers.clear(timer), armed = false;
  };
  return {
    clear,
    arm(delayMs) {
      if (clear(), disposed) return;
      armed = true;
      let generation = epoch;
      timer = timers.set(() => {
        disposed || epoch !== generation || (options.repeating || (armed = false), options.tick());
      }, delayMs);
    },
    /** Re-read live product state only once earlier writes have completed. */
    async run(write) {
      for (; inFlight; )
        try {
          await inFlight;
        } catch {
        }
      if (disposed) return;
      let pending = write();
      inFlight = pending;
      try {
        return await pending;
      } finally {
        inFlight = void 0;
      }
    },
    dispose() {
      disposed = true, clear();
    }
  };
}
var HOST_TAB_HIDDEN_REASON = "host";
function applyHostRibbonTabs(ribbon, hidden) {
  let element = ribbon, noFile = hidden.has(FILE_RIBBON_TAB);
  element.noFile !== noFile && (element.noFile = noFile);
  for (let panel of ribbon.children) {
    if (!(panel instanceof HTMLElement)) continue;
    let tab = panel.dataset.ribbonTab;
    !tab || "addIn" in panel.dataset || element.setTabHidden?.(tab, HOST_TAB_HIDDEN_REASON, hidden.has(tab));
  }
}
function inHostHiddenTab(node) {
  return (node.closest("[data-ribbon-tab]")?.dataset.tabHiddenBy ?? "").split(" ").includes(HOST_TAB_HIDDEN_REASON);
}
var HOST_REGION_ATTRIBUTE = "data-office-region", HostRegionHost = class {
  #container;
  #callbackKeys;
  #attribute;
  #label;
  #renderer;
  #context;
  #result;
  #element;
  /** The latest context as the product passed it, callbacks included. */
  #latest;
  constructor(container, options = {}) {
    this.#container = container, this.#callbackKeys = /* @__PURE__ */ new Set(["close", ...options.callbackKeys ?? []]), this.#attribute = options.attribute ?? HOST_REGION_ATTRIBUTE, this.#label = options.label ?? "[ooxml-ui]";
  }
  /** The container this host fills. */
  get container() {
    return this.#container;
  }
  /** True while a renderer is mounted. */
  get mounted() {
    return this.#renderer !== void 0;
  }
  /** Mount `renderer`, or deliver a changed `context` to the mounted one. */
  render(renderer, latest) {
    this.#latest = latest;
    let context = this.#stable(latest);
    if (this.#container.setAttribute(this.#attribute, context.region), !sameRenderer(renderer, this.#renderer)) {
      this.#unmount(), this.#renderer = renderer, this.#context = context, this.#mount(renderer, context);
      return;
    }
    this.#context && sameRegionContext(this.#context, context, this.#callbackKeys) || (this.#context = context, this.#element ? this.#element.context = context : this.#guard(() => this.#result?.update?.(context)));
  }
  /** Tear the renderer down and empty the container. */
  destroy() {
    this.#unmount(), this.#renderer = void 0, this.#context = void 0, this.#latest = void 0;
  }
  /**
   * `context` with its callbacks swapped for stable ones that call the latest product
   * callback, so a renderer that kept an older context never calls a stale closure.
   */
  #stable(context) {
    let latest = () => this.#latest ?? context, call = (key) => (...args) => latest()[key]?.(...args), stable = { ...context };
    for (let key of this.#callbackKeys) key in context && (stable[key] = call(key));
    return stable;
  }
  #mount(renderer, context) {
    if (typeof renderer == "function") {
      let result = this.#guard(() => renderer(this.#container, context));
      this.#result = typeof result == "function" ? { destroy: result } : result ?? void 0;
      return;
    }
    let spec = typeof renderer == "string" ? { element: renderer } : renderer, element = this.#guard(() => this.#container.ownerDocument.createElement(spec.element));
    element && (Object.assign(element, spec.properties), this.#element = element, this.#element.context = context, this.#container.append(element));
  }
  #unmount() {
    let result = this.#result;
    this.#result = void 0, this.#guard(() => result?.destroy?.()), this.#element?.remove(), this.#element = void 0;
  }
  #guard(run) {
    try {
      return run();
    } catch (error) {
      console.error(`${this.#label} A host region renderer threw:`, error);
      return;
    }
  }
};
function createHostBackstagePages(backstage, options) {
  let pages = [], hosts = /* @__PURE__ */ new Map(), container = (page) => {
    let host = hosts.get(page.id);
    if (host) return host;
    let element = backstage.ownerDocument.createElement("div");
    return element.dataset.backstagePage = hostBackstageItemId(page.id), options.pageClass && (element.className = options.pageClass), element.hidden = true, backstage.append(element), host = new HostRegionHost(element, options.label ? { label: options.label } : {}), hosts.set(page.id, host), host;
  }, render = (page, host) => {
    let region = hostBackstageRegionId(page.id);
    host.render(page.render, options.context(region, page));
  }, drop = (id) => {
    let host = hosts.get(id);
    host && (host.destroy(), host.container.remove(), hosts.delete(id));
  };
  return {
    items(builtIn) {
      return placeHostBackstagePages(builtIn, pages, (page) => ({
        id: hostBackstageItemId(page.id),
        label: page.label,
        ...page.group === "footer" ? { group: "footer" } : {}
      }));
    },
    setPages(next) {
      pages = acceptedHostBackstagePages(next);
      let kept = new Set(pages.map((page) => page.id));
      for (let id of [...hosts.keys()]) kept.has(id) || drop(id);
      for (let page of pages) {
        let host = hosts.get(page.id);
        host?.mounted && render(page, host);
      }
    },
    show(itemId) {
      let id = hostBackstagePageId(itemId), page = id === void 0 ? void 0 : pages.find((candidate) => candidate.id === id);
      return page ? (render(page, container(page)), true) : false;
    },
    refresh() {
      for (let page of pages) {
        let host = hosts.get(page.id);
        host?.mounted && render(page, host);
      }
    },
    destroy() {
      for (let id of [...hosts.keys()]) drop(id);
    }
  };
}

export { HOST_REGION_ATTRIBUTE, HOST_TAB_HIDDEN_REASON, HostRegionHost, applyHostRibbonTabs, createHostBackstagePages, createRecoveryScheduler, inHostHiddenTab };
