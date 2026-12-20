import { defineCommentsPane, OfficeUiCommentsPane } from './chunk-TZ2VVY2T.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { parseAddress, formatAddress, commentMentionSpans } from 'ooxml-core/xlsx';

var mentionsOf = (message) => {
  let mentions = commentMentionSpans(message).map(({ start, length, name }) => ({
    start,
    length,
    name
  }));
  return mentions.length ? { mentions } : {};
};
function excelCommentThreads(comments) {
  return comments.filter((comment) => comment.replies !== void 0).sort((a, b) => a.address.row - b.address.row || a.address.col - b.address.col).map((comment) => {
    let id = formatAddress(comment.address);
    return {
      id,
      anchorLabel: id,
      resolved: comment.resolved ?? false,
      comments: [
        {
          id: `${id}:0`,
          author: comment.author,
          text: comment.text,
          ...mentionsOf(comment),
          ...comment.date ? { created: comment.date } : {}
        },
        ...(comment.replies ?? []).map((reply, index) => ({
          id: `${id}:${index + 1}`,
          author: reply.author,
          text: reply.text,
          ...mentionsOf(reply),
          ...reply.date ? { created: reply.date } : {}
        }))
      ]
    };
  });
}
function createCommentsPane(ctx, element) {
  let doc = element.ownerDocument;
  defineCommentsPane(doc.defaultView?.customElements);
  let pane = doc.createElement("office-ui-comments-pane");
  if (!(pane instanceof OfficeUiCommentsPane)) return;
  pane.listOnly = true, pane.addEventListener("thread-select", (event) => {
    if (!(event instanceof CustomEvent) || typeof event.detail?.threadId != "string") return;
    let active = parseAddress(event.detail.threadId);
    active && (ctx.selection.set({ active, anchor: active, ranges: [{ start: active, end: active }] }), ctx.grid()?.scrollTo(active));
  });
  let heading = doc.createElement("h2"), close = doc.createElement("button");
  close.type = "button", close.className = "xve-icon-button", close.textContent = "\xD7";
  let header = doc.createElement("header");
  header.append(heading, close);
  let add = doc.createElement("button");
  add.type = "button", add.className = "xve-comments-new", element.append(header, add, pane);
  let opener = null, source, threadsDirty = true, locale, refresh = () => {
    if (element.hidden) return;
    let sheet = ctx.workbook()?.sheets[ctx.activeSheet()], active = ctx.selection.get().active;
    pane.activeThreadId = formatAddress(active), add.disabled = !ctx.commands.isEnabled("review.new-comment"), add.title = add.disabled ? ctx.t(
      sheet ? ctx.readOnly() ? "Read-only" : "Editing comments is unavailable." : "No workbook is open."
    ) : "";
    let liveLocale = ctx.locale();
    locale !== liveLocale && (locale = liveLocale, heading.textContent = ctx.t("Comments"), element.setAttribute("aria-label", heading.textContent), close.setAttribute("aria-label", ctx.t("Close")), add.textContent = ctx.t("New Comment"), pane.locale = liveLocale, pane.labels = {
      heading: "",
      list: heading.textContent,
      resolved: ctx.t("Resolved"),
      empty: ctx.t("There are no comments on this sheet.")
    }), (threadsDirty || source !== sheet?.comments) && (source = sheet?.comments, pane.threads = excelCommentThreads(source ?? []), threadsDirty = false);
  };
  ctx.onModelChange((change) => {
    element.hidden || !change || typeof change != "object" || !("kind" in change) || ["annotations", "batch", "undo", "redo", "remote", "load"].some(
      (kind) => kind === change.kind
    ) && (threadsDirty = true);
  });
  let dismiss = () => {
    element.hidden = true, ctx.requestRender(), opener instanceof HTMLElement && opener.isConnected ? opener.focus({ preventScroll: true }) : ctx.grid()?.focus(), opener = null;
  };
  return close.addEventListener("click", dismiss), add.addEventListener("click", () => {
    ctx.commands.run("review.new-comment");
  }), element.addEventListener("keydown", (event) => {
    event.key !== "Escape" || event.defaultPrevented || (event.preventDefault(), event.stopPropagation(), dismiss());
  }), {
    refresh,
    toggle(trigger) {
      if (!element.hidden) return dismiss();
      opener = trigger, element.hidden = false, threadsDirty = true, refresh(), (add.disabled ? close : add).focus(), ctx.requestRender();
    }
  };
}

export { createCommentsPane };
