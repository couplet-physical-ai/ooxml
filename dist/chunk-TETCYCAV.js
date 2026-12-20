// src/dialog/dialog-session.ts
function createDialogSession(options) {
  let { element, confirm, cancel } = options, done = false, submitting = false, resolve, result = new Promise((settle2) => {
    resolve = settle2;
  }), listeners = [], listen = (target, name, handler) => {
    target.addEventListener(name, handler), listeners.push(() => target.removeEventListener(name, handler));
  }, close = (value) => {
    if (!done) {
      done = true;
      for (let remove of listeners) remove();
      options.finish(value), resolve(value);
    }
  }, settle = (value) => {
    !done && value !== void 0 && close(value);
  }, failed = (error) => {
    done || options.error?.(error);
  }, submit = () => {
    if (!(done || submitting)) {
      if (!options.submit) return close();
      try {
        let outcome = options.submit();
        if (outcome && typeof outcome.then == "function") {
          submitting = !0;
          let disabled = confirm?.disabled;
          confirm && (confirm.disabled = !0), Promise.resolve(outcome).then(settle, failed).finally(() => {
            submitting = !1, confirm && !done && (confirm.disabled = disabled ?? !1);
          });
        } else settle(outcome);
      } catch (error) {
        failed(error);
      }
    }
  };
  return listen(element, "office-dialog-close", (event) => {
    event.preventDefault(), close();
  }), cancel && listen(cancel, "click", () => close()), confirm && listen(confirm, "click", submit), listen(element, "keydown", (raw) => {
    let event = raw;
    if (!event.defaultPrevented) {
      if (event.key === "Escape")
        event.preventDefault(), close();
      else if (event.key === "Enter" && confirm && !confirm.disabled) {
        let target = event.target;
        (options.enter?.(event) ?? (target?.tagName === "INPUT" && !["checkbox", "radio", "file"].includes(target.type))) && (event.preventDefault(), submit());
      }
    }
  }), { result, submit, close, dispose: () => close() };
}

export { createDialogSession };
