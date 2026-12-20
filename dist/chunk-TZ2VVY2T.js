import { OfficeElement, controlStyles, flag, present, definer } from './chunk-RC3W3CDI.js';
import { nothing, html } from 'lit';
import { ifDefined } from 'lit/directives/if-defined.js';
import { repeat } from 'lit/directives/repeat.js';

// src/comments/types.ts
var DEFAULT_COMMENTS_LABELS = {
  heading: "Comments",
  list: "Comments",
  close: "Close comments",
  newComment: "New comment",
  add: "Add comment",
  reply: "Reply",
  resolve: "Resolve",
  reopen: "Reopen",
  resolved: "Resolved",
  edit: "Edit",
  save: "Save",
  cancel: "Cancel",
  delete: "Delete",
  edited: "Edited",
  empty: "No comments"
};
function commentInitials(author) {
  let words = author.trim().split(/\s+/).filter(Boolean);
  return (words.length > 1 ? [words[0], words.at(-1)] : words).map((word) => [...word][0] ?? "").join("").toLocaleUpperCase();
}
function formatCommentTime(created, locale) {
  if (!created) return "";
  if (!/^\d{4}-\d{2}-\d{2}/.test(created)) return created;
  let date = new Date(created);
  if (Number.isNaN(date.getTime())) return created;
  try {
    return new Intl.DateTimeFormat(locale, { dateStyle: "medium", timeStyle: "short" }).format(
      date
    );
  } catch {
    return created;
  }
}

// raw-css:src/comments/comments-pane.css?raw
var comments_pane_default = `:host {
	box-sizing: border-box;
	display: flex;
	flex-direction: column;
	gap: var(--office-space-2);
	width: var(--office-comments-pane-width);
	padding: var(--office-space-2-5) var(--office-space-3);
	overflow-y: auto;
	border-inline-start: var(--office-border-width) solid var(--office-border);
	background: var(--office-surface);
	color: var(--office-foreground);
	font: var(--office-font-size-sm) / var(--office-line-height) var(--office-font);
}
:host([hidden]) {
	display: none;
}
:host([list-only]) {
	width: auto;
	padding: 0;
	border: 0;
	background: transparent;
}
.header {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: var(--office-space-2);
}
h2 {
	margin: 0;
	font-size: var(--office-font-size);
	font-weight: var(--office-font-weight-bold);
}
.composer,
.reply,
.edit {
	display: flex;
	flex-direction: column;
	align-items: flex-start;
	gap: var(--office-space-1);
}
textarea {
	box-sizing: border-box;
	width: 100%;
	min-height: var(--office-control-height-lg);
	resize: vertical;
	padding: var(--office-space-1) var(--office-space-1-5);
	font: inherit;
	color: inherit;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-background);
}
button {
	min-height: var(--office-input-height);
	padding: var(--office-space-0) var(--office-space-2);
	font: inherit;
	color: inherit;
	cursor: pointer;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-background);
}
button:disabled,
textarea:disabled {
	opacity: 0.5;
	cursor: default;
}
.threads {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-2);
}
.thread {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-1-5);
	padding: var(--office-space-2);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-background);
	cursor: pointer;
}
.thread[aria-current='true'] {
	border-color: var(--office-accent);
	box-shadow: inset var(--office-border-width-thick) 0 0 var(--office-accent);
}
.thread[data-resolved='true'] {
	opacity: 0.65;
}
.anchor {
	display: flex;
	align-items: center;
	gap: var(--office-space-1-5);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}
.anchor-label {
	font-weight: var(--office-font-weight-medium);
}
.badge {
	padding: 0 var(--office-space-1);
	border-radius: var(--office-radius-full);
	background: var(--office-selected);
}
.comment {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-1);
	cursor: auto;
}
.comment.reply {
	margin-inline-start: var(--office-space-3);
	padding-inline-start: var(--office-space-2);
	border-inline-start: var(--office-border-width) solid var(--office-border);
}
.meta {
	display: flex;
	align-items: center;
	gap: var(--office-space-1-5);
	min-width: 0;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}
.avatar {
	display: inline-grid;
	flex: none;
	place-items: center;
	width: var(--office-comment-avatar-size);
	height: var(--office-comment-avatar-size);
	border-radius: 50%;
	background: var(--office-accent);
	color: var(--office-accent-foreground);
	font-size: var(--office-font-size-2xs);
	font-weight: var(--office-font-weight-bold);
}
.author {
	overflow: hidden;
	color: var(--office-foreground);
	font-weight: var(--office-font-weight-medium);
	text-overflow: ellipsis;
	white-space: nowrap;
}
time {
	margin-inline-start: auto;
	white-space: nowrap;
}
.text {
	margin: 0;
	white-space: pre-wrap;
	overflow-wrap: anywhere;
}
u.underline-double {
	text-decoration-style: double;
}
u.underline-dotted {
	text-decoration-style: dotted;
}
u.underline-dashed {
	text-decoration-style: dashed;
}
u.underline-wavy {
	text-decoration-style: wavy;
}
.mention {
	color: var(--office-accent, #0f6cbd);
	font-weight: var(--office-font-weight-medium);
}
.actions {
	display: flex;
	flex-wrap: wrap;
	gap: var(--office-space-1);
}
.empty {
	margin: 0;
	color: var(--office-muted-foreground);
}
.thread:focus-visible,
textarea:focus-visible,
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
@media (forced-colors: active) {
	.thread[aria-current='true'] {
		border-color: Highlight;
	}
	.avatar {
		border: var(--office-border-width) solid CanvasText;
	}
}
`;

// src/comments/mentions.ts
var usable = (text, mentions) => (mentions ?? []).filter(
  (m) => Number.isFinite(m.start) && Number.isFinite(m.length) && m.length > 0 && m.start >= 0 && m.start + m.length <= text.length
).sort((a, b) => a.start - b.start);
function commentSegments(text, mentions) {
  let body = String(text ?? ""), segments = [], cursor = 0;
  for (let mention of usable(body, mentions))
    mention.start < cursor || (mention.start > cursor && segments.push({ kind: "text", text: body.slice(cursor, mention.start) }), segments.push({
      kind: "mention",
      text: body.slice(mention.start, mention.start + mention.length),
      ...mention.id !== void 0 ? { id: mention.id } : {},
      ...mention.name !== void 0 ? { name: mention.name } : {}
    }), cursor = mention.start + mention.length);
  return cursor < body.length && segments.push({ kind: "text", text: body.slice(cursor) }), segments;
}
function mentionQueryAt(text, caret) {
  let body = String(text ?? ""), end = Math.max(0, Math.min(caret, body.length));
  for (let index = end - 1; index >= 0; index -= 1) {
    let character = body[index];
    if (character === "@")
      return index > 0 && !/\s/u.test(body[index - 1]) ? null : { query: body.slice(index + 1, end).toLowerCase(), start: index };
    if (/\s/u.test(character)) return null;
  }
  return null;
}
function insertMention(text, mentions, caret, candidate) {
  let body = String(text ?? ""), at = Math.max(0, Math.min(caret, body.length)), active = mentionQueryAt(body, at), start = active ? active.start : at, end = at, label = `@${candidate.name}`, delta = label.length + 1 - (end - start), next = (mentions ?? []).filter((m) => m.start >= end || m.start + m.length <= start).map((m) => m.start >= end ? { ...m, start: m.start + delta } : m);
  return next.push({ start, length: label.length, id: candidate.id, name: candidate.name }), next.sort((a, b) => a.start - b.start), {
    text: `${body.slice(0, start)}${label} ${body.slice(end)}`,
    mentions: next,
    caret: start + label.length + 1
  };
}

// src/comments/comments-pane.ts
var INTERACTIVE = /* @__PURE__ */ new Set(["BUTTON", "TEXTAREA", "INPUT", "A", "SELECT"]), OfficeUiCommentsPane = class extends OfficeElement {
  static styles = controlStyles(comments_pane_default);
  static properties = {
    threads: { attribute: false },
    activeThreadId: { attribute: "active-thread-id", type: String },
    readOnly: { attribute: "read-only", ...flag },
    listOnly: { attribute: "list-only", ...flag },
    closable: flag,
    addDisabled: { attribute: "add-disabled", ...flag },
    currentAuthor: { attribute: "current-author", type: String },
    canResolve: { attribute: false },
    canDelete: { attribute: false },
    labels: { attribute: false },
    classNames: { attribute: false },
    locale: { type: String }
  };
  focusedId;
  editing;
  constructor() {
    super(), this.threads = [], this.activeThreadId = null, this.readOnly = false, this.listOnly = false, this.closable = false, this.addDisabled = false, this.currentAuthor = null, this.canResolve = null, this.canDelete = null, this.labels = {}, this.classNames = {}, this.locale = null;
  }
  get text() {
    return { ...DEFAULT_COMMENTS_LABELS, ...this.labels };
  }
  get locked() {
    return present(this.readOnly);
  }
  /** The thread that takes Tab focus: the last one focused, else the active one, else the first. */
  get rovingId() {
    let ids = this.threads.map((thread) => thread.id);
    return this.focusedId && ids.includes(this.focusedId) ? this.focusedId : this.activeThreadId && ids.includes(this.activeThreadId) ? this.activeThreadId : ids[0];
  }
  card(id) {
    return id === void 0 ? null : [...this.renderRoot.querySelectorAll(".thread")].find(
      (card) => card.dataset.threadId === id
    ) ?? null;
  }
  /** Focus the current thread, or the new-comment box when there is none. */
  focus(options) {
    let target = this.card(this.rovingId) ?? this.renderRoot.querySelector("textarea");
    target ? target.focus(options) : super.focus(options);
  }
  /** Start composing even when the pane already has a selected thread. */
  focusComposer() {
    this.renderRoot.querySelector("textarea.new")?.focus();
  }
  submitNew() {
    let box = this.renderRoot.querySelector("textarea.new"), text = box?.value.trim();
    !box || !text || this.locked || present(this.addDisabled) || (box.value = "", this.fire("comment-add", { text }));
  }
  submitReply(threadId) {
    let box = this.card(threadId)?.querySelector("textarea.reply-box"), text = box?.value.trim();
    !box || !text || this.locked || (box.value = "", this.fire("comment-reply", { threadId, text }));
  }
  startEdit({ id, author, text }) {
    this.editing = { id, author, text }, this.requestUpdate(), this.renderRoot.querySelector("textarea.edit-box")?.focus();
  }
  stopEdit() {
    this.editing = void 0, this.requestUpdate();
  }
  editConflict(comment) {
    return !!this.text.editConflict && this.editing?.id === comment.id && (this.editing.text !== comment.text || this.editing.author !== comment.author || comment.author !== this.currentAuthor || !!comment.textReadOnly);
  }
  saveEdit(thread, comment) {
    if (this.editConflict(comment) || comment.textReadOnly || comment.author !== this.currentAuthor)
      return;
    let text = this.renderRoot.querySelector("textarea.edit-box")?.value;
    text?.trim() && (this.stopEdit(), !(text === comment.text || this.locked) && this.fire("comment-edit", { threadId: thread.id, commentId: comment.id, text }));
  }
  /** Ctrl+Enter (Cmd+Enter) posts from any box, like Office. */
  onBoxKey(event, submit) {
    event.key === "Enter" && (event.ctrlKey || event.metaKey) && !event.isComposing && (event.preventDefault(), submit());
  }
  onEditKey(event, thread, comment) {
    if (event.key !== "Escape") return this.onBoxKey(event, () => this.saveEdit(thread, comment));
    event.preventDefault(), event.stopPropagation(), this.stopEdit();
  }
  select(threadId) {
    this.focusedId = threadId, this.requestUpdate(), this.fire("thread-select", { threadId });
  }
  onThreadClick(event, threadId) {
    event.composedPath().some((node) => node instanceof HTMLElement && INTERACTIVE.has(node.tagName)) || this.select(threadId);
  }
  onListKey(event) {
    let card = event.composedPath()[0];
    if (!(card instanceof HTMLElement) || !card.classList.contains("thread")) return;
    let ids = this.threads.map((thread) => thread.id), at = ids.indexOf(card.dataset.threadId ?? "");
    if (at < 0) return;
    let move = {
      ArrowDown: Math.min(at + 1, ids.length - 1),
      ArrowUp: Math.max(at - 1, 0),
      Home: 0,
      End: ids.length - 1
    }[event.key];
    move !== void 0 ? (event.preventDefault(), this.focusedId = ids[move], this.requestUpdate(), this.card(this.focusedId)?.focus()) : (event.key === "Enter" || event.key === " ") && (event.preventDefault(), this.select(ids[at]));
  }
  renderActions(thread, comment, first) {
    if (present(this.listOnly)) return nothing;
    let l = this.text, locked = this.locked, own = !!this.currentAuthor && comment.author === this.currentAuthor && !comment.textReadOnly, threadId = thread.id, status = thread.resolved ? "reopen" : "resolve", resolvable = first && (this.canResolve?.(thread) ?? true), deletable = this.canDelete?.(thread, comment) ?? true;
    return html`<div class="actions"
			>${resolvable ? html`<button type="button" data-action=${status} ?disabled=${locked} @click=${() => thread.resolved ? this.fire("thread-reopen", { threadId }) : this.fire("thread-resolve", { threadId })}>${thread.resolved ? l.reopen : l.resolve}</button>` : nothing}${own && this.editing?.id !== comment.id ? html`<button type="button" data-action="edit" ?disabled=${locked} @click=${() => this.startEdit(comment)}>${l.edit}</button>` : nothing}${deletable ? html`<button
							type="button"
							data-action="delete"
							?disabled=${locked}
							@click=${() => this.fire("comment-delete", { threadId, commentId: comment.id })}
							>${l.delete}</button
						>` : nothing}</div
		>`;
  }
  /** Use the plain text if the displayed runs are stale. */
  commentBody(comment) {
    return !comment.mentions?.length && comment.displayRuns?.map((run) => run.text).join("") === comment.text ? comment.displayRuns.map((run) => {
      let value = run.text;
      return run.bold && (value = html`<strong>${value}</strong>`), run.italic && (value = html`<em>${value}</em>`), run.underline && (value = html`<u
						class=${ifDefined(run.underlineStyle && `underline-${run.underlineStyle}`)}
						>${value}</u
					>`), run.strike && (value = html`<s>${value}</s>`), run.verticalAlign === "subscript" && (value = html`<sub>${value}</sub>`), run.verticalAlign === "superscript" && (value = html`<sup>${value}</sup>`), value;
    }) : comment.mentions?.length ? commentSegments(comment.text, comment.mentions).map(
      (segment) => segment.kind === "mention" ? html`<span class="mention" data-mention="">${segment.text}</span>` : segment.text
    ) : comment.text;
  }
  renderComment(thread, comment, first) {
    let l = this.text, time = formatCommentTime(comment.created, this.locale ?? void 0), body = this.editing?.id === comment.id && !this.locked ? html`<div class="edit">
						<textarea
							class="edit-box"
							aria-label=${l.edit}
							.value=${l.editConflict ? this.editing.text : comment.text}
							@keydown=${(event) => this.onEditKey(event, thread, comment)}
						></textarea
						>${this.editConflict(comment) ? html`<div role="alert">${l.editConflict}</div>` : nothing}<div
							class="actions"
							><button
								type="button"
								data-action="save"
								?disabled=${this.editConflict(comment)}
								@click=${() => this.saveEdit(thread, comment)}
								>${l.save}</button
							><button type="button" data-action="cancel" @click=${() => this.stopEdit()}
								>${l.cancel}</button
							></div
						></div
					>` : html`<p class="text">${this.commentBody(comment)}</p>`;
    return html`<div
			class="comment ${first ? "root" : "reply"} ${this.classNames.comment ?? ""}"
			data-comment-id=${comment.id}
			data-resolved=${String(thread.resolved)}
			><div class="meta"
				><span
					class="avatar"
					aria-hidden="true"
					style=${ifDefined(comment.color ? `background:${comment.color}` : void 0)}
					>${comment.initials || commentInitials(comment.author)}</span
				><span class="author">${comment.author}</span
				>${time ? html`<time datetime=${ifDefined(comment.created)}>${time}</time>` : nothing}${comment.edited ? html`<span class="edited">${l.edited}</span>` : nothing}</div
			>${body}${this.renderActions(thread, comment, first)}</div
		>`;
  }
  renderThread(thread, roving) {
    let l = this.text, [first, ...replies] = thread.comments, badge = thread.resolved && l.resolved, anchor = thread.anchorLabel || badge ? html`<div class="anchor"
						>${thread.anchorLabel ? html`<span class="anchor-label">${thread.anchorLabel}</span>` : nothing}${badge ? html`<span class="badge">${l.resolved}</span>` : nothing}</div
					>` : nothing, reply = present(this.listOnly) ? nothing : html`<div class="reply">
					<textarea
						class="reply-box"
						aria-label=${l.reply}
						placeholder=${l.reply}
						?disabled=${this.locked}
						@keydown=${(event) => this.onBoxKey(event, () => this.submitReply(thread.id))}
					></textarea
					><button
						type="button"
						data-action="reply"
						?disabled=${this.locked}
						@click=${() => this.submitReply(thread.id)}
						>${l.reply}</button
					></div
				>`;
    return html`<article
			role="listitem"
			class="thread ${this.classNames.thread ?? ""}"
			data-thread-id=${thread.id}
			data-resolved=${String(thread.resolved)}
			aria-current=${ifDefined(thread.id === this.activeThreadId ? "true" : void 0)}
			tabindex=${thread.id === roving ? "0" : "-1"}
			@click=${(event) => this.onThreadClick(event, thread.id)}
			>${anchor}${first ? this.renderComment(thread, first, true) : nothing}${replies.map((comment) => this.renderComment(thread, comment, false))}${reply}</article
		>`;
  }
  render() {
    let l = this.text, closable = present(this.closable), header = l.heading || closable ? html`<div class="header"
						>${l.heading ? html`<h2>${l.heading}</h2>` : nothing}${closable ? html`<button type="button" class="close" data-action="close" aria-label=${l.close} @click=${() => this.fire("comments-close", {})}>${l.close}</button>` : nothing}</div
					>` : nothing, composer = present(this.listOnly) ? nothing : html`<div class="composer">
					<textarea
						class="new"
						aria-label=${l.newComment}
						placeholder=${l.newComment}
						?disabled=${this.locked}
						@keydown=${(event) => this.onBoxKey(event, () => this.submitNew())}
					></textarea
					><button
						type="button"
						data-action="add"
						?disabled=${this.locked || present(this.addDisabled)}
						@click=${() => this.submitNew()}
						>${l.add}</button
					></div
				>`, roving = this.rovingId, list = this.threads.length ? html`<div class="threads" role="list" aria-label=${l.list} @keydown=${this.onListKey}
					>${repeat(
      this.threads,
      (thread) => thread.id,
      (thread) => this.renderThread(thread, roving)
    )}</div
				>` : html`<p class="empty">${l.empty}</p>`;
    return html`${header}${composer}${list}`;
  }
}, defineCommentsPane = definer("office-ui-comments-pane", () => OfficeUiCommentsPane);

export { DEFAULT_COMMENTS_LABELS, OfficeUiCommentsPane, commentInitials, defineCommentsPane, formatCommentTime, insertMention, mentionQueryAt };
