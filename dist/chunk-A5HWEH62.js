import { TeamsLitElement, LOCALE_HOST, teamsI18n, inheritLocale, requestTeamsMessages, pushLocale } from './chunk-HTV3INCR.js';
import { regionKeyDirection, moveRegionFocus } from './chunk-EHK5NIEB.js';
import { eventArgs, listenEvents, bindElement, syncClassName } from './chunk-VDVXF3BW.js';
import { pickProps } from './chunk-BBPZZE7Q.js';
import { stateOf } from './chunk-GNK4RELN.js';
import { saveExtension, withExtension, downloadBytes, blobFor } from './chunk-KELTLSIO.js';
import { THEME_CSS, installOfficeUiTheme } from './chunk-EI3LIISV.js';
import { defineMenuButton, defineMenuItem, defineSwitch } from './chunk-CTSB7KYE.js';
import { defineMessageDialog, confirmDialog, promptDialog } from './chunk-UBTDBINW.js';
import { registerIcon, getIcon } from './chunk-BLDJNF5J.js';
import { initialsOf, definePresence } from './chunk-442Y4HNT.js';
import { definer, withTokens, OfficeElement, controlStyles } from './chunk-RC3W3CDI.js';
import { nothing, html, unsafeCSS, svg } from 'lit';
import { repeat } from 'lit/directives/repeat.js';
import { filterActivity, ACTIVITY_FILTERS, localZone, startOfDay, addDays, occurrencesBetween, dayKey, zonedToUtc, viewDays, zonedParts, shiftAnchor, layoutDay, mentionQueryAt, filterMentionTargets, insertMention, MAX_ATTACHMENTS, mentionsUser, mentionSegments, detectContentKind, contentUrl, readContent, sortFiles, filterFiles, parseServerConfig, STATUS_DURATIONS, MAX_STATUS_MESSAGE_CHARS, isPresenceStatus, PRESENCE_STATUSES, isStatusDuration, IDLE_MINUTE_CHOICES, sanitizeChannelName, MAX_CHANNEL_NAME_CHARS, MAX_CHANNEL_TOPIC_CHARS, MAX_CHAT_MEMBERS, occurrenceAt, MAX_RECURRENCE_COUNT, MINUTE_MS, MAX_MEETING_TITLE, MAX_MEETING_DESCRIPTION, isWorkspaceId, offsetMinutes, markdownBlocks, repeatChoices, serverOrigin, probeTeamsAccounts, requestTeamsSession, signOutTeamsSession, checkTeamsSession, createTeamsClient, sanitizeAttachment, markdownInline, TeamsSignInError, DEFAULT_CHANNEL } from 'ooxml-core/teams';
import { readableTextColor, hslToRgb, toHex } from 'ooxml-core/color';
import { live } from 'lit/directives/live.js';
import { translateCollabText } from 'ooxml-core/i18n';
import { keyed } from 'lit/directives/keyed.js';

// src/teams/activity-shortcuts.ts
var ACTIVITY_KEYS = {
  unread: "u",
  mentions: "m",
  readAll: "k"
}, COMPOSE_SHORTCUT_LABEL = "Alt+Shift+R";
function activityShortcutLabel(action) {
  return `Control+Alt+${ACTIVITY_KEYS[action].toUpperCase()}`;
}
function allowsTeamsShortcut(event, shortcut) {
  let compose = shortcut === "compose";
  return !(event.defaultPrevented || event.isComposing || event.getModifierState("AltGraph") || event.ctrlKey === compose || !event.altKey || event.shiftKey !== compose || event.metaKey || (shortcut ? event.key.toLowerCase() !== (compose ? "r" : "e") : event.repeat) || event.composedPath().some(
    (node) => node instanceof HTMLElement && (node.matches('dialog, [role="dialog"], [role="alertdialog"]') || shortcut !== "search" && (node.isContentEditable || node.matches('input, textarea, select, [role="textbox"]')))
  ));
}
function activityShortcut(event) {
  if (allowsTeamsShortcut(event))
    switch (event.key.toLowerCase()) {
      case ACTIVITY_KEYS.unread:
        return "unread";
      case ACTIVITY_KEYS.mentions:
        return "mentions";
      case ACTIVITY_KEYS.readAll:
        return "readAll";
    }
}

// raw-css:src/teams/reset.css?raw
var reset_default = ":host{box-sizing:border-box;font:var(--office-font-size) var(--office-font);color:var(--office-foreground)}*,:before,:after{box-sizing:inherit}button{font:inherit;color:inherit;cursor:pointer}button:focus-visible,textarea:focus-visible,input:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}svg.icon{fill:none;stroke:currentColor;width:1.25em;height:1.25em;stroke-width:var(--office-icon-stroke);stroke-linecap:round;stroke-linejoin:round;flex:none}";

// src/teams/base.ts
var withStyles = (css) => controlStyles(reset_default, css), TeamsElement = class extends OfficeElement {
  static syncUpdates = false;
  static properties = { locale: { type: String } };
  constructor() {
    super(), this.locale = "";
  }
  get [LOCALE_HOST]() {
    return true;
  }
  get i18n() {
    return teamsI18n(this.locale);
  }
  t(key, params) {
    return this.i18n.t(key, params);
  }
  tn(key, count, params) {
    return this.i18n.tn(key, count, params);
  }
  /** The accessible name of the host element itself, rewritten with every update. */
  hostLabel() {
  }
  connectedCallback() {
    super.connectedCallback(), inheritLocale(this);
  }
  update(changed) {
    requestTeamsMessages(this.locale, () => this.requestUpdate()), super.update(changed);
    let label = this.hostLabel();
    label !== void 0 && this.setAttribute("aria-label", label), changed.has("locale") && pushLocale(this);
  }
};
function colorFor(id) {
  let hue = 0;
  for (let ch of id) hue = (hue * 31 + ch.charCodeAt(0)) % 360;
  let { r, g, b } = hslToRgb(hue, 0.45, 0.42);
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`.toLowerCase();
}
var DAY_MS = 864e5;
function formatTime(ts, locale) {
  return new Date(ts).toLocaleTimeString(teamsI18n(locale).intl, {
    hour: "2-digit",
    minute: "2-digit"
  });
}
function dayKind(ts, now = Date.now()) {
  let start = (t) => new Date(t).setHours(0, 0, 0, 0), diff = Math.round((start(now) - start(ts)) / DAY_MS);
  return diff === 0 ? "today" : diff === 1 ? "yesterday" : "other";
}
function dayLabel(ts, now = Date.now(), locale) {
  let i18n = teamsI18n(locale), kind = dayKind(ts, now);
  return kind === "today" ? i18n.t("time.today") : kind === "yesterday" ? i18n.t("time.yesterday") : new Date(ts).toLocaleDateString(i18n.intl, {
    weekday: "long",
    month: "long",
    day: "numeric"
  });
}
function formatSize(bytes, locale) {
  if (bytes === void 0) return "";
  let i18n = teamsI18n(locale), number = (n, digits = 0) => new Intl.NumberFormat(i18n.intl, {
    maximumFractionDigits: digits,
    minimumFractionDigits: digits
  }).format(n);
  return bytes < 1024 ? i18n.t("size.bytes", { size: number(bytes) }) : bytes < 1048576 ? i18n.t("size.kb", { size: number(Math.round(bytes / 1024)) }) : i18n.t("size.mb", { size: number(bytes / 1048576, 1) });
}
function formatMeetingTimes(start, end, locale, zone = localZone()) {
  let changesOffset = offsetMinutes(start, zone) !== offsetMinutes(end, zone), clock = new Intl.DateTimeFormat(teamsI18n(locale).intl, {
    hour: "numeric",
    minute: "2-digit",
    timeZone: zone,
    ...changesOffset ? { timeZoneName: "shortOffset" } : {}
  });
  return [clock.format(start), clock.format(end)];
}
function formatWhen(start, end, locale, zone = localZone()) {
  let intl = teamsI18n(locale).intl, day = new Date(start).toLocaleDateString(intl, {
    weekday: "short",
    month: "short",
    day: "numeric",
    timeZone: zone
  }), [startTime, endTime] = formatMeetingTimes(start, end, locale, zone), tail = dayKey(start, zone) === dayKey(end, zone) ? endTime : `${new Date(end).toLocaleDateString(intl, { month: "short", day: "numeric", timeZone: zone })}, ${endTime}`;
  return `${day}, ${startTime} - ${tail}`;
}

// src/teams/i18n/describe.ts
function describeActivityIn(item, i18n) {
  let where = item.chat ? item.channelName : `# ${item.channelName}`, actor = item.actorName;
  switch (item.kind) {
    case "mention":
      return i18n.t("activity.mention", { actor, where });
    case "reply":
      return i18n.t("activity.reply", { actor, where });
    case "reaction":
      return item.emoji ? i18n.t("activity.reactionEmoji", { actor, emoji: item.emoji }) : i18n.t("activity.reaction", { actor });
    case "pin":
      return i18n.t("activity.pin", { actor, where });
    case "meeting":
      return i18n.t("activity.meeting", { title: item.channelName });
  }
}
var GLYPHS = {
  back: "M12.5 4 6.5 10l6 6",
  pin: "M7 3h6l-1 5 3 3H5l3-3ZM10 11v6",
  send: "M3 10 17 3l-4 14-3-6Zm7 1 7-8",
  paperclip: "M15 9.5l-5.5 5.5a3.5 3.5 0 0 1-5-5l6-6a2.3 2.3 0 0 1 3.3 3.3l-6 6a1.2 1.2 0 0 1-1.7-1.7L11 6",
  smile: "M3 10a7 7 0 1 0 14 0 7 7 0 1 0-14 0M7.5 8v.5M12.5 8v.5M7 12c1.5 2 4.5 2 6 0",
  reply: "M8 4 3 9l5 5M3 9h9a5 5 0 0 1 5 5v2",
  hash: "M7.5 3 6 17M14 3l-1.5 14M4 7.5h13M3 12.5h13",
  users: "M7 9a2.5 2.5 0 1 0 0-5 2.5 2.5 0 0 0 0 5ZM2.5 16c0-2.5 2-4 4.5-4s4.5 1.5 4.5 4M13 8.5a2 2 0 1 0 0-4M14 12c2 .3 3.5 1.6 3.5 4",
  phone: "M5 3h3l1.5 4-2 1.2a8 8 0 0 0 4.3 4.3L13 10.5l4 1.5v3a2 2 0 0 1-2 2A12 12 0 0 1 3 5a2 2 0 0 1 2-2Z",
  folder: "M3 5.5h5l1.5 2H17v8H3Z",
  calendar: "M3.5 5h13v11.5h-13ZM3.5 8.5h13M7 3v3M13 3v3",
  more: "M5 10h.01M10 10h.01M15 10h.01",
  mic: "M10 3a2.5 2.5 0 0 0-2.5 2.5v4a2.5 2.5 0 0 0 5 0v-4A2.5 2.5 0 0 0 10 3ZM5 9.5a5 5 0 0 0 10 0M10 14.5V17",
  micOff: "M10 3a2.5 2.5 0 0 0-2.5 2.5v4a2.5 2.5 0 0 0 5 0v-4A2.5 2.5 0 0 0 10 3ZM5 9.5a5 5 0 0 0 10 0M10 14.5V17M3 3l14 14",
  video: "M3 6h9v8H3ZM12 9l5-3v8l-5-3",
  videoOff: "M3 6h9v8H3ZM12 9l5-3v8l-5-3M3 3l14 14",
  screenShare: "M3 4h14v9H3ZM7 17h6M10 13v4M10 10V6M8 8l2-2 2 2",
  hand: "M7 10V4.5a1 1 0 0 1 2 0V9M9 9V3.5a1 1 0 0 1 2 0V9M11 9V4.5a1 1 0 0 1 2 0V10M13 8.5a1 1 0 0 1 2 0V12a5 5 0 0 1-5 5h-.5A4.5 4.5 0 0 1 5 13.5L4 10.5a1 1 0 0 1 2-.5l1 2",
  phoneOff: "M3 11c4-3 10-3 14 0l-1.5 2.5-3-1V10a9 9 0 0 0-5 0v2.5l-3 1Z",
  chat: "M3 4h14v9H8l-5 4z",
  bell: "M5 14h10l-1.5-2V8.5a3.5 3.5 0 0 0-7 0V12ZM8.5 16.5a1.5 1.5 0 0 0 3 0",
  at: "M13 10a3 3 0 1 1-6 0 3 3 0 0 1 6 0ZM13 10v1.2a1.8 1.8 0 0 0 3.6 0V10a6.6 6.6 0 1 0-2.6 5.2"
};
for (let [name, d] of Object.entries(GLYPHS)) registerIcon(name, d);
function icon(name) {
  let found = getIcon(name);
  return found ? html`<svg class="icon" viewBox=${found.viewBox ?? "0 0 20 20"} aria-hidden="true">
		${svg`<path d=${found.d}></path>`}
	</svg>` : "";
}

// raw-css:src/teams/activity-feed.css?raw
var activity_feed_default = ":host{flex-direction:column;min-height:0;display:flex;overflow:hidden}header{justify-content:space-between;align-items:center;gap:var(--office-space-2);padding:var(--office-space-3) var(--office-space-3) var(--office-space-1);display:flex}h2{font-size:var(--office-font-size-lg);font-weight:var(--office-font-weight-bold);margin:0}.read-all{padding:var(--office-space-1) var(--office-space-2);border-radius:var(--office-radius);color:var(--office-teams-brand-ink);font-size:var(--office-font-size-sm);background:0 0;border:0}.read-all:hover:not(:disabled){background:var(--office-selected)}.read-all:disabled{color:var(--office-teams-text-subtle);cursor:default}.filters{gap:var(--office-space-1);padding:var(--office-space-1) var(--office-space-3) var(--office-space-2);flex-wrap:wrap;display:flex}.filters button{align-items:center;gap:var(--office-space-1);padding:var(--office-space-1) var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-full);font-size:var(--office-font-size-sm);background:0 0;display:inline-flex}.filters button:hover{background:var(--office-selected)}.filters button[aria-pressed=true]{border-color:var(--office-teams-brand);background:var(--office-teams-brand-subtle);color:var(--office-teams-brand-ink);font-weight:var(--office-font-weight-bold)}.count{min-width:1.4em;padding:0 var(--office-space-1);border-radius:var(--office-radius-full);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);font-size:var(--office-font-size-3xs);text-align:center;line-height:1.6}ul{min-height:0;padding:0 var(--office-space-2) var(--office-space-2);flex:1;margin:0;list-style:none;overflow-y:auto}li{position:relative}.item{align-items:flex-start;gap:var(--office-space-3);width:100%;padding:var(--office-space-2) var(--office-space-3);border-radius:var(--office-radius-md);color:inherit;text-align:start;background:0 0;border:0;display:flex}.item:hover{background:var(--office-selected)}.item[aria-current=true]{background:var(--office-teams-brand-subtle)}.face{flex:none;position:relative}.kind{border-radius:var(--office-radius-full);background:var(--office-teams-brand);width:1.5em;height:1.5em;color:var(--office-teams-brand-foreground);place-items:center;display:grid;position:absolute;inset-block-end:calc(-1 * var(--office-space-1));inset-inline-end:calc(-1 * var(--office-space-1))}.kind svg{width:.9em;height:.9em}.text{flex-direction:column;flex:1;min-width:0;display:flex}.line{text-overflow:ellipsis;white-space:nowrap;overflow:hidden}li[data-unread=true] .line{font-weight:var(--office-font-weight-bold)}.preview{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm);text-overflow:ellipsis;white-space:nowrap;overflow:hidden}.when{align-items:flex-end;gap:var(--office-space-1);color:var(--office-teams-text-subtle);font-size:var(--office-font-size-xs);flex-direction:column;flex:none;display:flex}.dot{border-radius:var(--office-radius-full);background:var(--office-teams-brand);width:.7em;height:.7em}.toggle{border-radius:var(--office-radius);background:var(--office-popover);width:2em;height:2em;color:var(--office-teams-text-subtle);box-shadow:var(--office-shadow-teams);border:0;place-items:center;display:none;position:absolute;inset-block-end:var(--office-space-1);inset-inline-end:var(--office-space-2)}li:hover .toggle,li:focus-within .toggle{display:grid}.empty{padding:var(--office-space-4);color:var(--office-teams-text-subtle);text-align:center;margin:0}@media (pointer:coarse){.filters button,.read-all{min-height:var(--office-touch-target,44px)}.toggle{width:var(--office-touch-target,44px);height:var(--office-touch-target,44px);display:grid}}@media (forced-colors:active){.filters button[aria-pressed=true],.item[aria-current=true]{forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}}";

// src/teams/activity-feed.ts
var FILTER_KEY = {
  all: "activity.filter.all",
  unread: "activity.filter.unread",
  mentions: "activity.filter.mentions",
  replies: "activity.filter.replies",
  reactions: "activity.filter.reactions"
}, KIND_ICON = {
  mention: "at",
  reply: "reply",
  reaction: "smile",
  pin: "pin",
  meeting: "calendar"
}, EMPTY_KEY = {
  all: "activity.empty.all",
  unread: "activity.empty.unread",
  mentions: "activity.empty.mentions",
  replies: "activity.empty.replies",
  reactions: "activity.empty.reactions"
};
function activityTime(ts, now = Date.now(), locale) {
  let kind = dayKind(ts, now);
  if (kind === "today") return formatTime(ts, locale);
  let i18n = teamsI18n(locale);
  return kind === "yesterday" ? i18n.t("time.yesterday") : new Date(ts).toLocaleDateString(i18n.intl, { month: "short", day: "numeric" });
}
var OfficeUiActivityFeed = class extends TeamsElement {
  static styles = withStyles(activity_feed_default);
  static properties = {
    items: { attribute: false },
    filter: { type: String, reflect: true },
    selectedId: { type: String, attribute: "selected-id" },
    keyboardShortcuts: { type: Boolean, attribute: "keyboard-shortcuts" }
  };
  constructor() {
    super(), this.items = [], this.filter = "all", this.selectedId = "", this.keyboardShortcuts = false;
  }
  get unread() {
    return this.items.filter((item) => !item.read).length;
  }
  focusCurrentFilterFrom(event) {
    this.shadowRoot?.activeElement === event.currentTarget && this.renderRoot.querySelector('button[aria-pressed="true"]')?.focus();
  }
  render() {
    let shown = filterActivity(this.items, this.filter), unread = this.unread;
    return html`
			<header>
				<h2>${this.t("activity.title")}</h2>
				<button
					type="button"
					class="read-all"
					aria-keyshortcuts=${this.keyboardShortcuts ? activityShortcutLabel("readAll") : nothing}
					?disabled=${unread === 0}
					@click=${(event) => {
      this.focusCurrentFilterFrom(event), this.fire("office-activity-read-all", {});
    }}
				>
					${this.t("activity.markAllRead")}
				</button>
			</header>
			<div class="filters" role="group" aria-label=${this.t("activity.filterLabel")}>
				${ACTIVITY_FILTERS.map(
      (value) => html`<button
							type="button"
							aria-pressed=${String(this.filter === value)}
							aria-keyshortcuts=${this.keyboardShortcuts && (value === "unread" || value === "mentions") ? activityShortcutLabel(value) : nothing}
							@click=${() => {
        this.filter = value, this.fire("office-activity-filter", { filter: value });
      }}
						>
							${this.t(FILTER_KEY[value])}${value === "unread" && unread ? html` <span class="count">${unread}</span>` : nothing}
						</button>`
    )}
			</div>
			${shown.length ? html`<ul aria-label=${this.t("activity.feedLabel")}>
							${repeat(
      shown,
      (item) => item.id,
      (item) => this.row(item)
    )}
						</ul>` : html`<p class="empty" role="status">${this.t(EMPTY_KEY[this.filter])}</p>`}
		`;
  }
  row(item) {
    let line = describeActivityIn(item, this.i18n), toggle = this.t(item.read ? "activity.markUnread" : "activity.markRead");
    return html`<li data-unread=${String(!item.read)} data-kind=${item.kind}>
			<button
				type="button"
				class="item"
				aria-current=${this.selectedId === item.id ? "true" : "false"}
				aria-label=${`${item.read ? "" : `${this.t("activity.unreadPrefix")} `}${line}. ${item.preview}`}
				@click=${() => this.fire("office-activity-open", { id: item.id })}
			>
				<span class="face">
					<office-ui-avatar
						size="md"
						name=${item.actorName}
						seed=${item.actorId}
					></office-ui-avatar>
					<span class="kind" aria-hidden="true">${icon(KIND_ICON[item.kind])}</span>
				</span>
				<span class="text">
					<span class="line">${line}</span>
					<span class="preview">${item.preview}</span>
				</span>
				<span class="when">
					<time datetime=${new Date(item.ts).toISOString()}
						>${activityTime(item.ts, Date.now(), this.locale)}</time
					>
					${item.read ? nothing : html`<span class="dot" aria-hidden="true"></span>`}
				</span>
			</button>
			<button
				type="button"
				class="toggle"
				title=${toggle}
				aria-label=${toggle}
				aria-description=${item.preview ? `${line}. ${item.preview}` : line}
				@click=${(event) => {
      this.filter === "unread" && !item.read && this.focusCurrentFilterFrom(event), this.fire("office-activity-read", { id: item.id, read: !item.read });
    }}
			>
				${icon(item.read ? "bell" : "check")}
			</button>
		</li>`;
  }
}, defineActivityFeed = definer("office-ui-activity-feed", () => OfficeUiActivityFeed);

// raw-css:src/teams/app-rail.css?raw
var app_rail_default = ':host{background:var(--office-teams-rail);border-inline-end:var(--office-border-width) solid var(--office-teams-divider);width:5em;display:block}ul{align-items:center;gap:var(--office-space-1);padding:var(--office-space-2) 0;flex-direction:column;margin:0;list-style:none;display:flex}button{align-items:center;gap:var(--office-space-0);width:4.4em;padding:var(--office-space-2) 0;border-radius:var(--office-radius-md);color:var(--office-teams-text-subtle);background:0 0;border:0;flex-direction:column;display:flex;position:relative}button:hover{background:var(--office-selected)}button[aria-current=page]{color:var(--office-teams-brand-ink);font-weight:var(--office-font-weight-bold)}button[aria-current=page]:before{content:"";width:var(--office-space-1);border-radius:var(--office-radius-full);background:var(--office-teams-brand);position:absolute;inset-block:20%;inset-inline-start:calc(-1 * var(--office-space-1))}.glyph{place-items:center;font-size:1.3em;display:grid;position:relative}.label{font-size:var(--office-font-size-2xs)}:host([hide-labels]) .label{display:none}.badge{min-width:1.5em;padding:0 var(--office-space-1);border-radius:var(--office-radius-full);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);font-size:var(--office-font-size-3xs);text-align:center;line-height:1.6;position:absolute;inset-block-start:-.4em;inset-inline-end:-.9em}.short{display:none}@media (width<=56em){:host{width:auto;padding-block-end:env(safe-area-inset-bottom,0);padding-inline:env(safe-area-inset-left,0) env(safe-area-inset-right,0);border-inline-end:0;border-block-start:var(--office-border-width) solid var(--office-teams-divider)}ul{padding:var(--office-space-1) var(--office-space-1);flex-direction:row;justify-content:space-around;align-items:stretch;gap:0}li{flex:1 1 0;min-width:0}button{width:100%;min-height:var(--office-touch-target,44px);padding:var(--office-space-1) 0;justify-content:center}button[aria-current=page]:before{width:auto;height:var(--office-space-1);inset-block:0 auto;inset-inline:25%}.label.has-short{display:none}.short{font-size:var(--office-font-size-2xs);text-overflow:ellipsis;white-space:nowrap;max-width:100%;display:inline;overflow:hidden}}@media (width<=56em) and (height<=30em){.label,.short{display:none}button{min-height:2.4em}}.more-item{display:none}.sheet{box-sizing:border-box;width:100%;max-width:100%;padding:var(--office-space-3) var(--office-space-3) calc(var(--office-space-3) + env(safe-area-inset-bottom,0));background:var(--office-popover);color:var(--office-foreground);box-shadow:var(--office-shadow-teams);border:0;border-start-start-radius:var(--office-radius-lg);border-start-end-radius:var(--office-radius-lg);margin:auto 0 0}.sheet::backdrop{background:var(--office-overlay)}.sheet ul{flex-direction:column;align-items:stretch;padding:0}.sheet li{flex:none}.sheet button{justify-content:flex-start;gap:var(--office-space-3);width:100%;min-height:var(--office-touch-target,44px);padding:var(--office-space-2) var(--office-space-3);font-size:var(--office-font-size);flex-direction:row}.sheet button.close{margin-top:var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-divider);justify-content:center}.sheet .label{font-size:var(--office-font-size);display:inline}@media (width<=56em){li[data-secondary=true]{display:none}.more-item{flex:1 1 0;min-width:0;display:block}.more .glyph{font-size:1.3em}}@media (forced-colors:active){button[aria-current=page]{forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}button[aria-current=page]:before{background:highlight}}';

// src/teams/app-rail.ts
var total = (n) => n > 99 ? "99+" : String(n), OfficeUiAppRail = class extends TeamsElement {
  static styles = withStyles(app_rail_default);
  static properties = {
    items: { attribute: false },
    selected: { type: String },
    hideLabels: { type: Boolean, attribute: "hide-labels", reflect: true },
    moreOpen: { state: true }
  };
  constructor() {
    super(), this.items = [], this.selected = "", this.hideLabels = false, this.moreOpen = false;
  }
  connectedCallback() {
    super.connectedCallback(), this.setAttribute("role", "navigation");
  }
  hostLabel() {
    return this.t("rail.appBar");
  }
  updated(changed) {
    let dialog = this.renderRoot.querySelector("dialog");
    !dialog || !changed.has("moreOpen") || (this.moreOpen && !dialog.open ? dialog.showModal() : !this.moreOpen && dialog.open && dialog.close());
  }
  closeMore() {
    this.moreOpen = false, this.updateComplete.then(
      () => this.renderRoot.querySelector(".more")?.focus()
    );
  }
  select(id) {
    this.moreOpen = false, this.fire("office-rail-select", { id });
  }
  render() {
    let secondary = this.items.filter((i) => i.secondary), badge = secondary.reduce((n, i) => n + (i.badge ?? 0), 0), inMore = secondary.some((i) => i.id === this.selected);
    return html`
			<ul>
				${this.items.map(
      (item) => html`
						<li data-secondary=${String(item.secondary === true)}>${this.button(item)}</li>
					`
    )}
				${secondary.length ? html`<li class="more-item">
								<button
									type="button"
									class="more"
									aria-label=${badge ? this.t("rail.moreUnread", { count: badge }) : this.t("rail.more")}
									aria-haspopup="dialog"
									aria-expanded=${String(this.moreOpen)}
									aria-current=${inMore ? "page" : "false"}
									@click=${() => this.moreOpen = true}
								>
									<span class="glyph">
										${icon("more")}
										${badge ? html`<span class="badge">${total(badge)}</span>` : nothing}
									</span>
									<span class="short" aria-hidden="true">${this.t("rail.more")}</span>
								</button>
							</li>` : nothing}
			</ul>
			${secondary.length ? html`<dialog
							class="sheet"
							aria-label=${this.t("rail.moreApps")}
							@cancel=${(e) => {
      e.preventDefault(), this.closeMore();
    }}
							@click=${(e) => {
      e.target === e.currentTarget && this.closeMore();
    }}
						>
							<ul>
								${secondary.map((item) => html`<li>${this.button(item, true)}</li>`)}
							</ul>
							<button type="button" class="close" @click=${() => this.closeMore()}>
								${this.t("common.close")}
							</button>
						</dialog>` : nothing}
		`;
  }
  button(item, sheet = false) {
    return html`<button
			type="button"
			aria-label=${item.label}
			title=${item.label}
			aria-current=${this.selected === item.id ? "page" : "false"}
			@click=${() => this.select(item.id)}
		>
			<span class="glyph">
				${icon(item.icon)}
				${item.badge ? html`<span class="badge">${total(item.badge)}</span>` : nothing}
			</span>
			<span class=${item.shortLabel && !sheet ? "label has-short" : "label"}>${item.label}</span>
			${item.shortLabel && !sheet ? html`<span class="short" aria-hidden="true">${item.shortLabel}</span>` : nothing}
		</button>`;
  }
}, defineAppRail = definer("office-ui-app-rail", () => OfficeUiAppRail);

// raw-css:src/teams/avatar.css?raw
var avatar_default = ':host{--_size:2.3em;width:var(--_size);height:var(--_size);flex:none;display:inline-block;position:relative}:host([size=sm]){--_size:1.7em}:host([size=lg]){--_size:3em}:host([size=xl]){--_size:6em}.face{border-radius:var(--office-radius-full);width:100%;height:100%;color:var(--office-call-foreground);font-size:calc(var(--_size) * .38);font-weight:var(--office-font-weight-bold);-webkit-user-select:none;user-select:none;place-items:center;display:grid}.presence{border-radius:var(--office-radius-full);border:var(--office-border-width-thick) solid var(--office-background);background:var(--office-presence-offline);width:32%;min-width:.5em;height:32%;min-height:.5em;position:absolute;inset-block-end:0;inset-inline-end:0}.presence[data-presence=available]{background:var(--office-presence-available)}.presence[data-presence=busy]{background:var(--office-presence-busy)}.presence[data-presence=away]{background:var(--office-presence-away)}.presence[data-presence=dnd]{background:var(--office-presence-busy)}.presence[data-presence=brb]{background:var(--office-presence-away)}.presence[data-presence=dnd]:after,.presence[data-presence=away]:after,.presence[data-presence=brb]:after{content:"";background:var(--office-background);margin:auto;position:absolute;inset:0}.presence[data-presence=dnd]:after{border-radius:var(--office-radius-full);width:60%;height:16%}.presence[data-presence=away]:after,.presence[data-presence=brb]:after{border-radius:var(--office-radius-full);width:14%;height:50%;inset-block:10% auto}.presence[data-presence=offline]{background:var(--office-background);border-color:var(--office-presence-offline);box-shadow:inset 0 0 0 var(--office-border-width-thick) var(--office-presence-offline)}';

// src/teams/avatar.ts
var PRESENCE_KEY = {
  available: "presence.available",
  busy: "presence.busy",
  dnd: "presence.dnd",
  brb: "presence.brb",
  away: "presence.away",
  offline: "presence.offline"
}, OfficeUiAvatar = class extends TeamsElement {
  static styles = withStyles(avatar_default);
  static properties = {
    name: { type: String },
    seed: { type: String },
    color: { type: String },
    size: { type: String, reflect: true },
    presence: { type: String, reflect: true }
  };
  constructor() {
    super(), this.name = "", this.seed = "", this.color = "", this.size = "md", this.presence = "";
  }
  willUpdate(changed) {
    if (changed.has("name") || changed.has("presence") || changed.has("locale")) {
      this.setAttribute("role", "img");
      let status = this.presence ? `, ${this.t(PRESENCE_KEY[this.presence])}` : "";
      this.setAttribute("aria-label", `${this.name}${status}`);
    }
  }
  render() {
    let background = this.color || colorFor(this.seed || this.name);
    return html`
			<span class="face" style="background:${background};color:${readableTextColor(background)}"
				>${initialsOf(this.name)}</span
			>
			${this.presence ? html`<span
							class="presence"
							data-presence=${this.presence}
							title=${this.t(PRESENCE_KEY[this.presence])}
						></span>` : ""}
		`;
  }
}, defineAvatar = definer("office-ui-avatar", () => OfficeUiAvatar);

// raw-css:src/teams/call-controls.css?raw
var call_controls_default = ":host{justify-content:space-between;align-items:center;gap:var(--office-space-4);padding:var(--office-space-2) var(--office-space-4);background:var(--office-call-background);color:var(--office-call-foreground);display:flex}.info{align-items:center;gap:var(--office-space-3);min-width:0;color:var(--office-call-muted-foreground);display:flex}.heading{text-overflow:ellipsis;white-space:nowrap;overflow:hidden}time{font-variant-numeric:tabular-nums}.actions{justify-content:flex-end;align-items:center;gap:var(--office-space-1-5);flex-wrap:wrap;display:flex}button{align-items:center;gap:var(--office-space-2);height:2.6em;padding:0 var(--office-space-3);border-radius:var(--office-radius-md);color:inherit;font-size:var(--office-font-size-sm);background:0 0;border:0;display:inline-flex}button:hover:not(:disabled){background:var(--office-call-control-hover)}button[aria-pressed=true]{background:var(--office-call-control);color:var(--office-call-foreground);box-shadow:inset 0 calc(-1 * var(--office-border-width-thick)) 0 var(--office-teams-brand)}button[data-off=true]{color:var(--office-call-danger)}button:disabled{opacity:.45;cursor:not-allowed}.leave{background:var(--office-call-danger);color:var(--office-call-foreground)}.leave:hover:not(:disabled){background:var(--office-call-danger-hover)}@media (width<=767px){.text,.info{display:none}}@media (forced-colors:active){button[aria-pressed=true]{forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}}";

// src/teams/call-controls.ts
var formatElapsed = (ms) => {
  let total2 = Math.max(0, Math.floor(ms / 1e3)), pad = (n) => String(n).padStart(2, "0"), h = Math.floor(total2 / 3600);
  return `${h ? `${h}:` : ""}${pad(Math.floor(total2 % 3600 / 60))}:${pad(total2 % 60)}`;
}, OfficeUiCallControls = class extends TeamsElement {
  static styles = withStyles(call_controls_default);
  static properties = {
    heading: { type: String },
    startedAt: { type: Number, attribute: "started-at" },
    mic: { type: Boolean },
    camera: { type: Boolean },
    screen: { type: Boolean },
    hand: { type: Boolean },
    panel: { type: String },
    shareUnavailable: { type: Boolean, attribute: "share-unavailable" },
    now: { state: true }
  };
  timer;
  constructor() {
    super(), this.heading = "", this.startedAt = 0, this.mic = false, this.camera = false, this.screen = false, this.hand = false, this.panel = "", this.shareUnavailable = false, this.now = Date.now();
  }
  connectedCallback() {
    super.connectedCallback(), this.setAttribute("role", "toolbar"), this.timer = setInterval(() => this.now = Date.now(), 1e3);
  }
  hostLabel() {
    return this.t("call.controls");
  }
  disconnectedCallback() {
    clearInterval(this.timer), super.disconnectedCallback();
  }
  willUpdate(_changed) {
    this.startedAt || (this.now = this.startedAt);
  }
  button(action, label, glyph, state = {}) {
    return html`
			<button
				type="button"
				data-action=${action}
				data-off=${String(!!state.off)}
				aria-label=${label}
				aria-pressed=${state.on === void 0 ? nothing : String(state.on)}
				title=${label}
				?disabled=${state.disabled}
				@click=${() => this.fire("office-call-action", { action })}
			>
				${icon(glyph)}<span class="text">${label}</span>
			</button>
		`;
  }
  render() {
    return html`
			<div class="info">
				<span class="heading">${this.heading}</span
				>${this.startedAt ? html`<time>${formatElapsed(this.now - this.startedAt)}</time>` : nothing}
			</div>
			<div class="actions">
				${this.button("chat", this.t("call.chat"), "chat", { on: this.panel === "chat" })}
				${this.button("people", this.t("call.people"), "users", { on: this.panel === "people" })}
				${this.button("hand", this.t(this.hand ? "call.lower" : "call.raise"), "hand", { on: this.hand })}
				${this.button("camera", this.t(this.camera ? "call.cameraOff" : "call.cameraOn"), this.camera ? "video" : "videoOff", { off: !this.camera })}
				${this.button("mic", this.t(this.mic ? "call.mute" : "call.unmute"), this.mic ? "mic" : "micOff", { off: !this.mic })}
				${this.button("screen", this.t(this.screen ? "call.stopSharing" : "call.share"), "screenShare", { on: this.screen, disabled: this.shareUnavailable })}
				<button
					type="button"
					class="leave"
					aria-label=${this.t("call.leaveCall")}
					@click=${() => this.fire("office-call-action", { action: "leave" })}
				>
					${icon("phoneOff")}<span class="text">${this.t("call.leave")}</span>
				</button>
			</div>
		`;
  }
}, defineCallControls = definer("office-ui-call-controls", () => OfficeUiCallControls);

// raw-css:src/teams/calendar-agenda.css?raw
var calendar_agenda_default = ":host{display:block;overflow:auto}header{padding:var(--office-space-3) var(--office-space-3) var(--office-space-2) var(--office-space-4);justify-content:space-between;align-items:center;display:flex}h2{font-size:var(--office-font-size-lg);margin:0}h3{margin:var(--office-space-3) var(--office-space-4) var(--office-space-1);color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm);font-weight:var(--office-font-weight-bold)}.new{border-radius:var(--office-radius-md);width:2.2em;height:2.2em;color:var(--office-teams-brand-ink);cursor:pointer;background:0 0;border:0;place-items:center;display:grid}.new:hover{background:var(--office-selected)}.empty{margin:var(--office-space-4);color:var(--office-teams-text-subtle)}ul{gap:var(--office-space-1);padding:0 var(--office-space-2);margin:0;list-style:none;display:grid}li{align-items:center;gap:var(--office-space-2);display:flex}.row{min-width:0;padding:var(--office-space-2) var(--office-space-3);border:0;border-inline-start:var(--office-border-width-thick) solid var(--office-teams-brand);border-radius:var(--office-radius);background:var(--office-teams-bubble);color:inherit;font:inherit;text-align:start;cursor:pointer;flex:1;display:grid}.row:hover{background:var(--office-selected)}.row[data-live=true]{border-inline-start-color:var(--office-call-live)}.time,.who{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-xs)}.title{font-weight:var(--office-font-weight-bold);text-overflow:ellipsis;white-space:nowrap;overflow:hidden}.join{padding:var(--office-space-2) var(--office-space-3);border-radius:var(--office-radius-md);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);font:inherit;cursor:pointer;border:0}.join:hover{background:var(--office-teams-brand-hover)}@media (pointer:coarse){.new,.row,.join{min-width:var(--office-touch-target,44px);min-height:var(--office-touch-target,44px)}}";

// src/teams/calendar-agenda.ts
var HORIZON_DAYS = 14, AGENDA_REFRESH_MS = 6e4, JOIN_WINDOW_MS = 15 * 6e4, OfficeUiCalendarAgenda = class extends TeamsElement {
  static styles = withStyles(calendar_agenda_default);
  static properties = {
    meetings: { attribute: false },
    zone: { type: String },
    now: { type: Number }
  };
  refreshTimer;
  constructor() {
    super(), this.meetings = [], this.zone = localZone(), this.now = 0;
  }
  connectedCallback() {
    super.connectedCallback(), this.requestUpdate(), this.refreshTimer = setInterval(() => {
      this.now || this.requestUpdate();
    }, AGENDA_REFRESH_MS);
  }
  disconnectedCallback() {
    clearInterval(this.refreshTimer), super.disconnectedCallback();
  }
  render() {
    let now = this.now || Date.now(), from = startOfDay(now, this.zone), to = addDays(from, HORIZON_DAYS, this.zone), rows = this.meetings.flatMap((m) => occurrencesBetween(m, from, to).map((o) => ({ o, m }))).filter(({ o }) => o.end > now).sort((a, b) => a.o.start - b.o.start), groups = /* @__PURE__ */ new Map();
    for (let row of rows) {
      let key = dayKey(row.o.start, this.zone), group = groups.get(key);
      if (!group) {
        let label = new Intl.DateTimeFormat(this.i18n.intl, {
          weekday: "long",
          month: "short",
          day: "numeric",
          timeZone: this.zone
        }).format(row.o.start);
        groups.set(
          key,
          group = {
            label: key === dayKey(now, this.zone) ? this.t("agenda.todayDate", { date: label }) : label,
            rows: []
          }
        );
      }
      group.rows.push(row);
    }
    return html`
			<header>
				<h2>${this.t("calendar.title")}</h2>
				<button
					class="new"
					type="button"
					title=${this.t("calendar.newMeeting")}
					aria-label=${this.t("calendar.newMeeting")}
					@click=${() => this.fire("office-agenda-new", {})}
				>
					${icon("plus")}
				</button>
			</header>
			${groups.size === 0 ? html`<p class="empty">${this.t("agenda.empty")}</p>` : repeat(
      groups,
      ([day]) => day,
      ([, g]) => html`<section>
									<h3>${g.label}</h3>
									<ul>
										${repeat(
        g.rows,
        ({ o }) => o.key,
        ({ o, m }) => this.row(o, m, now)
      )}
									</ul>
								</section>`
    )}
		`;
  }
  row(o, m, now) {
    let title = o.title ?? m.title, time = formatMeetingTimes(o.start, o.end, this.locale, this.zone).join(" - "), joinable = m.live || o.start - now <= JOIN_WINDOW_MS && o.end > now;
    return html`<li>
			<button
				type="button"
				class="row"
				data-live=${String(m.live)}
				aria-label=${`${title}, ${time}`}
				@click=${() => this.fire("office-agenda-open", { meetingId: m.id, start: o.start, ...o.recurrenceId !== void 0 ? { recurrenceId: o.recurrenceId } : {} })}
			>
				<span class="time">${time}</span>
				<span class="title">${title}</span>
				<span class="who">${m.mine ? this.t("agenda.youOrganized") : m.organizerName}</span>
			</button>
			${joinable ? html`<button
							type="button"
							class="join"
							aria-label=${`${this.t("agenda.join", { title })}, ${time}`}
							@click=${() => this.fire("office-agenda-join", { meetingId: m.id })}
						>
							${this.t(m.live ? "call.joinNow" : "call.join")}
						</button>` : ""}
		</li>`;
  }
}, defineCalendarAgenda = definer(
  "office-ui-calendar-agenda",
  () => OfficeUiCalendarAgenda
);

// raw-css:src/teams/calendar-view.css?raw
var calendar_view_default = ':host{--_hour:4em;background:var(--office-background);flex-direction:column;min-width:0;min-height:0;display:flex}.bar{align-items:center;gap:var(--office-space-2);padding:var(--office-space-3) var(--office-space-4);border-block-end:var(--office-border-width) solid var(--office-teams-divider);flex-wrap:wrap;display:flex}.range{font-size:var(--office-font-size-lg);flex:12em;margin:0}button{padding:var(--office-space-2) var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);color:inherit;font:inherit;cursor:pointer}button:hover{background:var(--office-selected)}.step{padding:var(--office-space-2);place-items:center;display:grid}.step.next .modes{border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);display:inline-flex;overflow:hidden}.modes button{border:0;border-radius:0}.modes button[aria-pressed=true]{background:var(--office-teams-brand-subtle);color:var(--office-teams-brand-ink);font-weight:var(--office-font-weight-bold)}.new{align-items:center;gap:var(--office-space-2);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);border-color:#0000;display:inline-flex}.new:hover{background:var(--office-teams-brand-hover)}.step.next svg{transform:scaleX(-1)}.scroller{flex:1;min-height:0;overflow:auto}.grid{grid-template-columns:4em repeat(var(--cols), minmax(0, 1fr));grid-template-rows:auto auto;min-width:0;display:grid}.corner,.head{z-index:3;background:var(--office-background);border-block-end:var(--office-border-width) solid var(--office-teams-divider);position:sticky;inset-block-start:0}.head{padding:var(--office-space-2) 0;border-block-start:0;border-inline-end:0;border-inline-start:var(--office-border-width) solid var(--office-teams-divider);border-radius:0;justify-items:center;display:grid}.head:focus-visible{outline:var(--office-border-width-thick) solid var(--office-teams-brand);outline-offset:calc(-1 * var(--office-border-width-thick))}.dow{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm)}.dom{border-radius:var(--office-radius-full);min-width:1.8em;height:1.8em;font-size:var(--office-font-size-lg);place-items:center;display:grid}.head[aria-current=date] .dom{background:var(--office-teams-brand);color:var(--office-teams-brand-foreground)}.hours{grid-template-rows:repeat(24, var(--_hour));display:grid}.hours span{white-space:nowrap;color:var(--office-teams-text-subtle);font-size:var(--office-font-size-xs);text-align:end;padding-inline-end:var(--office-space-2);transform:translateY(-.6em)}.column{height:calc(24 * var(--_hour));border-inline-start:var(--office-border-width) solid var(--office-teams-divider);background-image:linear-gradient(to bottom, var(--office-teams-divider) var(--office-border-width), transparent var(--office-border-width));background-size:100% var(--_hour);position:relative}.column[data-today=true]{background-color:var(--office-teams-brand-subtle)}.event{box-sizing:border-box;width:calc(100% / var(--span));height:calc(var(--height) * 1%);min-height:1.6em;padding:var(--office-space-1) var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-brand);border-inline-start-width:var(--office-border-width-thick);border-radius:var(--office-radius);background:var(--office-popover);text-align:start;z-index:1;align-content:start;display:grid;position:absolute;inset-block-start:calc(var(--top) * 1%);inset-inline-start:calc(var(--col) / var(--span) * 100%);overflow:hidden}.event[data-mine=true]{background:var(--office-teams-bubble-own)}.event[data-live=true]{border-color:var(--office-call-live)}.event-title{font-weight:var(--office-font-weight-bold);font-size:var(--office-font-size-sm);text-overflow:ellipsis;white-space:nowrap;overflow:hidden}.event[data-short=true]{align-content:center}.event[data-short=true] .event-time{display:none}.event-time{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-xs);text-overflow:ellipsis;white-space:nowrap;overflow:hidden}.now{z-index:2;height:var(--office-border-width-thick);background:var(--office-danger);pointer-events:none;position:absolute;inset-block-start:calc(var(--top) * 1%);inset-inline:0}.now:before{content:"";width:var(--office-space-2);height:var(--office-space-2);border-radius:var(--office-radius-full);background:var(--office-danger);position:absolute;inset-block-start:calc(-1 * var(--office-space-1));inset-inline-start:calc(-1 * var(--office-space-1))}@media (width<=40em){:host{--_hour:4em}.grid{grid-template-columns:3.8em repeat(var(--cols), minmax(0, 1fr))}.bar button{min-height:2.75em}.modes button{padding-inline:var(--office-space-2)}}@media (forced-colors:active){.head[aria-current=date] .dom{forced-color-adjust:none;color:highlighttext;background:highlight}.modes button[aria-pressed=true]{forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}}';

// src/teams/calendar-view.ts
var MODES = [
  { id: "workweek", label: "calendar.workWeek" },
  { id: "week", label: "calendar.week" },
  { id: "day", label: "calendar.day" }
], SLOT_MINUTES = 30, FIRST_VISIBLE_HOUR = 8, OfficeUiCalendarView = class extends TeamsElement {
  static styles = withStyles(calendar_view_default);
  static properties = {
    meetings: { attribute: false },
    zone: { type: String },
    now: { type: Number },
    mode: { type: String, reflect: true },
    anchor: { state: true },
    tick: { state: true }
  };
  timer;
  scrolled = false;
  resize;
  constructor() {
    super(), this.meetings = [], this.zone = localZone(), this.now = 0, this.mode = "workweek", this.anchor = 0, this.tick = 0;
  }
  clock() {
    return this.now || Date.now();
  }
  connectedCallback() {
    super.connectedCallback(), this.setAttribute("role", "region"), this.anchor || (this.anchor = this.clock()), globalThis.matchMedia?.("(max-width: 40em)").matches && this.mode === "workweek" && (this.mode = "day"), this.timer = setInterval(() => this.tick = this.clock(), 6e4), typeof ResizeObserver < "u" && (this.resize = new ResizeObserver(() => this.scrollToWorkday()), this.resize.observe(this));
  }
  hostLabel() {
    return this.t("calendar.title");
  }
  disconnectedCallback() {
    clearInterval(this.timer), this.resize?.disconnect(), super.disconnectedCallback();
  }
  updated() {
    this.scrollToWorkday();
  }
  /** Start the day at 8:00, once the grid has a size. */
  scrollToWorkday() {
    let scroller = this.renderRoot.querySelector(".scroller");
    this.scrolled || !scroller || scroller.clientHeight === 0 || (scroller.scrollTop = scroller.scrollHeight / 24 * FIRST_VISIBLE_HOUR, this.scrolled = true);
  }
  willUpdate(changed) {
    changed.has("now") && this.now && changed.get("now") === 0 && (this.anchor = this.now);
  }
  setMode(mode) {
    this.mode = mode, this.fire("office-calendar-mode", { mode });
  }
  range(days) {
    let first = days[0], last = days[days.length - 1], intl = this.i18n.intl, fmt = (opts, ms) => new Intl.DateTimeFormat(intl, { ...opts, timeZone: this.zone }).format(ms);
    return days.length === 1 ? fmt({ weekday: "long", month: "long", day: "numeric", year: "numeric" }, first.start) : new Intl.DateTimeFormat(intl, {
      month: "long",
      day: "numeric",
      year: "numeric",
      timeZone: this.zone
    }).formatRange(first.start, last.start);
  }
  newAt(day, event) {
    let box = event.currentTarget.getBoundingClientRect(), fraction = box.height ? (event.clientY - box.top) / box.height : 0, minute = Math.floor(Math.max(0, fraction) * 1440 / SLOT_MINUTES) * SLOT_MINUTES;
    this.fire("office-calendar-new", { start: this.slotStart(day, minute) });
  }
  slotStart(day, minute) {
    return zonedToUtc(
      { year: day.year, month: day.month, day: day.day, hour: 0, minute },
      this.zone
    );
  }
  newFromToolbar(days, today) {
    if (days.some((d) => d.start === today)) {
      this.fire("office-calendar-new", { start: 0 });
      return;
    }
    let anchorDay = startOfDay(this.anchor || this.clock(), this.zone), day = days.find((d) => d.start === anchorDay) ?? days[0];
    this.fire("office-calendar-new", { start: this.slotStart(day, FIRST_VISIBLE_HOUR * 60) });
  }
  render() {
    let now = this.clock(), days = viewDays(this.anchor || now, this.mode, this.zone), todayStart = startOfDay(now, this.zone), nowParts = zonedParts(now, this.zone);
    return html`
			<div class="bar">
				<h2 class="range" aria-live="polite">${this.range(days)}</h2>
				<button type="button" class="today" @click=${() => this.anchor = this.clock()}>
					${this.t("time.today")}
				</button>
				<button
					type="button"
					class="step"
					aria-label=${this.t(this.mode === "day" ? "calendar.previousDay" : "calendar.previousWeek")}
					@click=${() => this.anchor = shiftAnchor(this.anchor || now, this.mode, -1, this.zone)}
				>
					${icon("back")}
				</button>
				<button
					type="button"
					class="step next"
					aria-label=${this.t(this.mode === "day" ? "calendar.nextDay" : "calendar.nextWeek")}
					@click=${() => this.anchor = shiftAnchor(this.anchor || now, this.mode, 1, this.zone)}
				>
					${icon("back")}
				</button>
				<div class="modes" role="group" aria-label=${this.t("calendar.viewLabel")}>
					${MODES.map(
      (m) => html`<button
								type="button"
								aria-pressed=${String(this.mode === m.id)}
								@click=${() => this.setMode(m.id)}
							>
								${this.t(m.label)}
							</button>`
    )}
				</div>
				<button type="button" class="new" @click=${() => this.newFromToolbar(days, todayStart)}>
					${icon("plus")} ${this.t("calendar.newMeeting")}
				</button>
			</div>
			<div class="scroller">
				<div class="grid" style=${`--cols:${days.length}`}>
					<div class="corner"></div>
					${days.map((d) => this.dayHead(d, d.start === todayStart))}
					<div class="hours" aria-hidden="true">
						${Array.from({ length: 24 }, (_, h) => html`<span>${this.hourLabel(h)}</span>`)}
					</div>
					${days.map((d) => this.column(d, d.start === todayStart, nowParts.hour * 60 + nowParts.minute))}
				</div>
			</div>
		`;
  }
  hourLabel(hour) {
    return hour === 0 ? "" : new Date(Date.UTC(2e3, 0, 1, hour)).toLocaleTimeString(this.i18n.intl, {
      hour: "numeric",
      timeZone: "UTC"
    });
  }
  dayHead(day, today) {
    let name = new Intl.DateTimeFormat(this.i18n.intl, {
      weekday: "short",
      timeZone: this.zone
    }).format(day.start), date = this.range([day]);
    return html`<button
			type="button"
			class="head"
			aria-current=${today ? "date" : nothing}
			aria-label=${`${this.t("calendar.newMeeting")}: ${date}`}
			@click=${() => this.fire("office-calendar-new", { start: this.slotStart(day, FIRST_VISIBLE_HOUR * 60) })}
		>
			<span class="dow">${name}</span>
			<span class="dom">${day.day}</span>
		</button>`;
  }
  column(day, today, nowMinute) {
    let occurrences = this.meetings.flatMap(
      (m) => occurrencesBetween(m, day.start, day.end).map((o) => ({ o, m }))
    ), placed = layoutDay(
      occurrences.map((x) => x.o),
      day,
      this.zone
    ), byKey = new Map(occurrences.map((x) => [x.o.key, x.m])), label = new Intl.DateTimeFormat(this.i18n.intl, {
      weekday: "long",
      month: "long",
      day: "numeric",
      timeZone: this.zone
    }).format(day.start);
    return html`<div
			class="column"
			role="group"
			aria-label=${label}
			data-today=${String(today)}
			@click=${(e) => {
      e.target === e.currentTarget && this.newAt(day, e);
    }}
		>
			${placed.map((p) => {
      let meeting = byKey.get(p.occurrence.key), title = p.occurrence.title ?? meeting.title, time = formatMeetingTimes(
        p.occurrence.start,
        p.occurrence.end,
        this.locale,
        this.zone
      ).join(" - ");
      return html`<button
					type="button"
					class="event"
					data-live=${String(meeting.live)}
					data-mine=${String(meeting.mine)}
					data-short=${String(p.endMinute - p.startMinute <= 30)}
					aria-label=${`${title}, ${time}`}
					style=${`--top:${p.startMinute / 1440 * 100};--height:${(p.endMinute - p.startMinute) / 1440 * 100};--col:${p.column};--span:${p.columns}`}
					@click=${(e) => {
        e.stopPropagation(), this.fire("office-calendar-open", {
          meetingId: meeting.id,
          start: p.occurrence.start,
          ...p.occurrence.recurrenceId !== void 0 ? { recurrenceId: p.occurrence.recurrenceId } : {}
        });
      }}
				>
					<span class="event-title">${title}</span>
					<span class="event-time">${time}</span>
				</button>`;
    })}
			${today ? html`<span
							class="now"
							style=${`--top:${nowMinute / 1440 * 100}`}
							aria-hidden="true"
						></span>` : nothing}
		</div>`;
  }
}, defineCalendarView = definer("office-ui-calendar-view", () => OfficeUiCalendarView);

// raw-css:src/teams/call-grid.css?raw
var call_grid_default = ":host{background:var(--office-call-background);min-height:0;color:var(--office-call-foreground);display:block}.empty{height:100%;color:var(--office-call-muted-foreground);place-items:center;margin:0;display:grid}.grid{gap:var(--office-space-2);height:100%;padding:var(--office-space-2);grid-template-columns:repeat(var(--cols,1), minmax(0, 1fr));grid-auto-rows:minmax(0,1fr);display:grid}.grid[data-spotlight=true]{grid-template-columns:minmax(0,4fr) minmax(0,1fr);grid-template-rows:repeat(var(--rows,1), minmax(0, 1fr))}.grid[data-spotlight=true] .tile[data-main=true]{grid-row:1 / span var(--rows,1)}.tile{border-radius:var(--office-radius-lg);background:var(--office-call-tile);place-items:center;min-height:6em;display:grid;position:relative;overflow:hidden}video{object-fit:cover;background:var(--office-call-background);width:100%;height:100%;position:absolute;inset:0}.tile[data-screen=true] video{object-fit:contain}.tile[data-self=true] video{transform:scaleX(-1)}.tile[data-self=true][data-screen=true] video{transform:none}.name{align-items:center;gap:var(--office-space-1-5);max-width:calc(100% - 2 * var(--office-space-2));padding:var(--office-space-0) var(--office-space-2);border-radius:var(--office-radius-md);background:var(--office-call-scrim);font-size:var(--office-font-size-sm);display:flex;position:absolute;inset-block-end:var(--office-space-2);inset-inline-start:var(--office-space-2)}.name span:last-child{text-overflow:ellipsis;white-space:nowrap;overflow:hidden}.muted{color:var(--office-call-danger);display:grid}.hand{font-size:1.5em;position:absolute;inset-block-start:var(--office-space-2);inset-inline-end:var(--office-space-2)}.status{padding:0 var(--office-space-2);border-radius:var(--office-radius-md);background:var(--office-call-scrim);font-size:var(--office-font-size-xs);position:absolute;inset-block-start:var(--office-space-2);inset-inline-start:var(--office-space-2)}";

// src/teams/call-grid.ts
var gridColumns = (n) => Math.max(1, Math.ceil(Math.sqrt(n))), OfficeUiCallGrid = class extends TeamsElement {
  static styles = withStyles(call_grid_default);
  static properties = { participants: { attribute: false } };
  constructor() {
    super(), this.participants = [];
  }
  connectedCallback() {
    super.connectedCallback(), this.setAttribute("role", "list");
  }
  hostLabel() {
    return this.t("call.participants");
  }
  render() {
    let people = this.participants;
    if (people.length === 0) return html`<p class="empty">${this.t("call.nobody")}</p>`;
    let sharer = people.find((p) => p.screen), spotlight = sharer !== void 0 && people.length > 1, ordered = sharer ? [sharer, ...people.filter((p) => p !== sharer)] : people, style = `--cols:${gridColumns(people.length)};--rows:${Math.max(1, people.length - 1)}`;
    return html`
			<div class="grid" data-spotlight=${String(spotlight)} style=${style}>
				${repeat(
      ordered,
      (p) => p.id,
      (p, i) => this.tile(p, spotlight && i === 0)
    )}
			</div>
		`;
  }
  tile(p, main) {
    let showVideo = !!p.stream && (p.video || p.screen || !p.self), showAvatar = !showVideo || !p.video && !p.screen;
    return html`
			<div
				class="tile"
				role="listitem"
				data-self=${String(!!p.self)}
				data-screen=${String(!!p.screen)}
				data-main=${String(main)}
			>
				${showVideo ? html`<video
								autoplay
								playsinline
								.muted=${!!p.self}
								.srcObject=${p.stream ?? null}
							></video>` : nothing}
				${showAvatar ? html`<office-ui-avatar size="xl" name=${p.name} seed=${p.id}></office-ui-avatar>` : nothing}
				<div class="name">
					${p.audio === false ? html`<span class="muted">${icon("micOff")}</span>` : nothing}
					<span>${p.self ? this.t("common.nameYou", { name: p.name }) : p.name}</span>
				</div>
				${p.hand ? html`<span class="hand" role="img" aria-label=${this.t("call.handRaised")}>✋</span>` : nothing}
				${!p.self && p.connection && p.connection !== "connected" ? html`<span class="status"
								>${this.t(p.connection === "failed" ? "call.connectionFailed" : "call.connecting")}</span
							>` : nothing}
			</div>
		`;
  }
}, defineCallGrid = definer("office-ui-call-grid", () => OfficeUiCallGrid);

// raw-css:src/teams/channel-list.css?raw
var channel_list_default = ':host{display:block;overflow:auto}.team{padding:var(--office-space-1) var(--office-space-2) var(--office-space-1) var(--office-space-1);align-items:center;display:flex}.toggle{align-items:center;gap:var(--office-space-1);min-width:0;padding:var(--office-space-2);border-radius:var(--office-radius);font-weight:var(--office-font-weight-bold);text-align:start;background:0 0;border:0;flex:1;display:flex}.toggle:hover,.add:hover{background:var(--office-selected)}.chevron{transition:transform var(--office-duration-fast);display:grid}.chevron[data-open=true]{transform:rotate(90deg)}.name{text-overflow:ellipsis;white-space:nowrap;overflow:hidden}.add{border-radius:var(--office-radius);width:2em;height:2em;color:var(--office-teams-text-subtle);background:0 0;border:0;place-items:center;display:grid}ul{padding:0 var(--office-space-2);margin:0;list-style:none}ul[hidden]{display:none}.row{align-items:center;gap:var(--office-space-2);width:100%;padding:var(--office-space-2) var(--office-space-3) var(--office-space-2) var(--office-space-5);border-radius:var(--office-radius);color:var(--office-teams-text-subtle);text-align:start;background:0 0;border:0;display:flex;position:relative}.row:hover{background:var(--office-selected)}.row[aria-current=true]{background:var(--office-teams-brand-subtle);color:var(--office-foreground);font-weight:var(--office-font-weight-bold)}.row[aria-current=true]:before{content:"";width:var(--office-space-1);border-radius:var(--office-radius-full);background:var(--office-teams-brand);position:absolute;inset-block:20%;inset-inline-start:0}.row[data-unread=true]{color:var(--office-foreground);font-weight:var(--office-font-weight-bold)}.title{text-overflow:ellipsis;white-space:nowrap;flex:1;min-width:0;overflow:hidden}.live{color:var(--office-call-live);display:grid}.count{min-width:1.6em;padding:0 var(--office-space-1);border-radius:var(--office-radius-full);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);font-size:var(--office-font-size-xs);text-align:center;line-height:1.6}@media (pointer:coarse){.toggle,.add,.row{min-width:var(--office-touch-target,44px);min-height:var(--office-touch-target,44px)}}@media (forced-colors:active){.row[aria-current=true]{forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}.row[aria-current=true]:before{background:highlight}}';

// src/teams/channel-list.ts
var OfficeUiChannelList = class extends TeamsElement {
  static styles = withStyles(channel_list_default);
  static properties = {
    heading: { type: String },
    channels: { attribute: false },
    selectedId: { type: String, attribute: "selected-id" },
    collapsed: { state: true }
  };
  constructor() {
    super(), this.heading = "", this.channels = [], this.selectedId = "", this.collapsed = false;
  }
  render() {
    return html`
			<div class="team">
				<button
					class="toggle"
					type="button"
					aria-expanded=${String(!this.collapsed)}
					@click=${() => this.collapsed = !this.collapsed}
				>
					<span class="chevron" data-open=${String(!this.collapsed)}>${icon("chevronRight")}</span>
					<span class="name">${this.heading || this.t("channels.heading")}</span>
				</button>
				<button
					class="add"
					type="button"
					title=${this.t("channels.add")}
					aria-label=${this.t("channels.add")}
					@click=${() => this.fire("office-channel-create", {})}
				>
					${icon("plus")}
				</button>
			</div>
			<ul ?hidden=${this.collapsed}>
				${this.channels.map(
      (c) => html`
						<li>
							<button
								class="row"
								type="button"
								aria-current=${c.id === this.selectedId ? "true" : "false"}
								data-unread=${c.unread ? "true" : "false"}
								@click=${() => this.fire("office-channel-select", { id: c.id })}
							>
								${icon(c.kind === "direct" ? "message" : "hash")}
								<span class="title">${c.name}</span>
								${c.live ? html`<span class="live" title=${this.t("call.inProgress")}
												>${icon("video")}</span
											>` : ""}
								${c.unread ? html`<span class="count">${c.unread > 99 ? "99+" : c.unread}</span>` : ""}
							</button>
						</li>
					`
    )}
			</ul>
		`;
  }
}, defineChannelList = definer("office-ui-channel-list", () => OfficeUiChannelList);

// raw-css:src/teams/chat-composer.css?raw
var chat_composer_default = ":host{min-width:0;padding:0 var(--office-space-5) var(--office-space-4);flex:none;display:block}.typing{min-height:1.4em;color:var(--office-teams-text-subtle);font-size:var(--office-font-size-xs)}.box{border:var(--office-border-width) solid var(--office-teams-divider);border-block-end:var(--office-border-width-thick) solid var(--office-field-border);border-radius:var(--office-radius-md);background:var(--office-field-background);position:relative}.box:focus-within{border-block-end-color:var(--office-teams-brand)}.banner{padding:var(--office-space-1) var(--office-space-3);border-bottom:var(--office-border-width) solid var(--office-teams-divider);background:var(--office-teams-panel);font-size:var(--office-font-size-sm);justify-content:space-between;align-items:center;display:flex}textarea{width:100%;min-height:3.2em;max-height:12em;padding:var(--office-space-3);resize:none;color:inherit;font:inherit;background:0 0;border:0;outline:0;line-height:1.5;display:block;overflow-y:auto}.bar{align-items:center;gap:var(--office-space-1);padding:0 var(--office-space-2) var(--office-space-2);display:flex}.spacer{flex:1}.bar button,.banner button,.pending button{justify-content:center;align-items:center;gap:var(--office-space-1);border-radius:var(--office-radius);min-width:2.2em;height:2.2em;color:var(--office-teams-text-subtle);background:0 0;border:0;display:inline-flex}.bar button:hover:not(:disabled),.banner button:hover{background:var(--office-selected);color:var(--office-foreground)}.bar button:disabled{opacity:.45;cursor:not-allowed}.bar .send:not(:disabled){color:var(--office-teams-brand-ink)}.pending{gap:var(--office-space-1);padding:0 var(--office-space-3);flex-wrap:wrap;margin:0;list-style:none;display:flex}.pending button{padding:0 var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-divider);background:var(--office-teams-panel);font-size:var(--office-font-size-sm);color:var(--office-foreground)}.emoji{position:relative}.picker{z-index:2;gap:var(--office-space-0);padding:var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-popover);box-shadow:var(--office-shadow-teams);grid-template-columns:repeat(5,1fr);display:grid;position:absolute;inset-block-end:calc(100% + var(--office-space-1));inset-inline-start:0}.picker button{font-size:1.3em}textarea:focus-visible{outline:none}.box:focus-within{border-color:var(--office-teams-brand)}.pending{max-height:7em;padding-block-end:var(--office-space-2);overflow-y:auto}.pending li{min-width:0;max-width:100%}.pending button{max-width:100%;height:auto;min-height:2.4em}.file-label{text-overflow:ellipsis;white-space:nowrap;min-width:0;overflow:hidden}@media (width<=600px){:host{padding:0 var(--office-space-2) var(--office-space-2)}textarea{font-size:var(--office-font-size-touch);min-height:3em}}@media (pointer:coarse){.bar button,.banner button,.pending button,.picker button{min-width:var(--office-touch-target,44px);min-height:var(--office-touch-target,44px)}}.mentions{z-index:3;max-height:16em;padding:var(--office-space-1);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-popover);box-shadow:var(--office-shadow-teams);margin:0;list-style:none;position:absolute;inset-block-end:calc(100% + var(--office-space-1));inset-inline:0;overflow-y:auto}.mentions li{align-items:center;gap:var(--office-space-3);min-height:2.6em;padding:var(--office-space-1) var(--office-space-3);border-radius:var(--office-radius);cursor:pointer;display:flex}.mentions li[aria-selected=true],.mentions li:hover{background:var(--office-selected)}.mentions .name{font-weight:600}.mentions .hint{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-xs);margin-inline-start:auto}.mentions .everyone{background:var(--office-teams-brand-subtle);width:2em;height:2em;color:var(--office-teams-brand-ink);border-radius:50%;justify-content:center;align-items:center;font-weight:700;display:inline-flex}@media (pointer:coarse){.mentions li{min-height:var(--office-touch-target,44px)}}@media (forced-colors:active){.mentions li[aria-selected=true]{forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}}";
var EMOJI = [
  "\u{1F600}",
  "\u{1F604}",
  "\u{1F602}",
  "\u{1F642}",
  "\u{1F609}",
  "\u{1F60D}",
  "\u{1F914}",
  "\u{1F62E}",
  "\u{1F622}",
  "\u{1F621}",
  "\u{1F44D}",
  "\u{1F44E}",
  "\u{1F44F}",
  "\u{1F64F}",
  "\u{1F4AA}",
  "\u{1F389}",
  "\u{1F525}",
  "\u2764\uFE0F",
  "\u2705",
  "\u{1F440}"
], MAX_FILES = MAX_ATTACHMENTS, OfficeUiChatComposer = class extends TeamsElement {
  static styles = withStyles(chat_composer_default);
  static properties = {
    typing: { attribute: false },
    replyingTo: { attribute: false },
    editing: { type: Boolean },
    disabled: { type: Boolean, reflect: true },
    placeholder: { type: String },
    focusShortcut: { attribute: false },
    value: { type: String },
    files: { state: true },
    missingFiles: { attribute: false },
    emojiOpen: { state: true },
    mentionTargets: { attribute: false },
    picker: { state: true },
    pickerIndex: { state: true }
  };
  inserted = [];
  lastTyping = 0;
  constructor() {
    super(), this.typing = [], this.replyingTo = null, this.editing = false, this.disabled = false, this.placeholder = "", this.focusShortcut = false, this.value = "", this.files = [], this.missingFiles = [], this.emojiOpen = false, this.mentionTargets = [], this.picker = null, this.pickerIndex = 0;
  }
  focusMessage() {
    this.updateComplete.then(
      () => this.renderRoot.querySelector("textarea")?.focus({ preventScroll: true })
    );
  }
  resizeMessage() {
    let area = this.renderRoot.querySelector("textarea");
    area && (area.style.height = "auto", area.style.height = `${Math.min(area.scrollHeight, 160)}px`);
  }
  updated(changed) {
    changed.has("value") && this.resizeMessage(), (changed.has("replyingTo") || changed.has("editing")) && (this.replyingTo !== null || this.editing) && this.renderRoot.querySelector("textarea")?.focus();
  }
  get canSend() {
    return !this.disabled && !this.missingFiles.length && (this.value.trim() !== "" || this.files.length > 0);
  }
  submit() {
    if (!this.canSend) return;
    let { value: text, files, inserted: mentions } = this;
    this.value = "", this.files = [], this.inserted = [], this.emojiOpen = false, this.picker = null;
    let detail = { text, files, ...mentions.length ? { mentions } : {} };
    this.fire("office-chat-send", detail), this.focusMessage();
  }
  onInput(event) {
    this.value = event.target.value, this.syncPicker(), this.saveDraft();
    let now = Date.now();
    now - this.lastTyping > 2e3 && (this.lastTyping = now, this.fire("office-chat-typing", {}));
  }
  /** Open the picker while the caret sits in an `@query` that somebody matches. */
  syncPicker() {
    let area = this.renderRoot.querySelector("textarea"), query = area ? mentionQueryAt(this.value, area.selectionStart) : null;
    if (!query || filterMentionTargets(this.mentionTargets, query.query).length === 0) {
      this.picker = null;
      return;
    }
    (this.picker?.start !== query.start || this.picker.query !== query.query) && (this.pickerIndex = 0), this.picker = query;
  }
  pickerOptions() {
    return this.picker ? filterMentionTargets(this.mentionTargets, this.picker.query) : [];
  }
  chooseMention(target) {
    let area = this.renderRoot.querySelector("textarea"), picker = this.picker;
    if (!area || !picker) return;
    let next = insertMention(this.value, picker, area.selectionStart, target);
    this.value = next.text, this.inserted = [...this.inserted, target], this.picker = null, this.saveDraft(), this.updateComplete.then(() => {
      area.focus({ preventScroll: true }), area.setSelectionRange(next.caret, next.caret);
    });
  }
  /** Picker keys; true when the key was used. */
  pickerKey(event) {
    let options = this.pickerOptions();
    if (!this.picker || options.length === 0) return false;
    let selected = Math.min(this.pickerIndex, options.length - 1);
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      let step = event.key === "ArrowDown" ? 1 : -1;
      this.pickerIndex = (selected + step + options.length) % options.length;
    } else if (event.key === "Enter" && !event.shiftKey || event.key === "Tab")
      this.chooseMention(options[selected]);
    else if (event.key === "Escape") this.picker = null;
    else return false;
    return event.preventDefault(), true;
  }
  onEmojiKeydown(event) {
    !this.emojiOpen || event.key !== "Escape" || event.defaultPrevented || event.isComposing || (event.preventDefault(), event.stopPropagation(), this.emojiOpen = false, this.renderRoot.querySelector("[data-emoji-toggle]")?.focus({ preventScroll: true }));
  }
  onKeydown(event) {
    if (!event.isComposing && !this.pickerKey(event)) {
      if (event.key === "Escape" && this.emojiOpen) {
        event.preventDefault(), this.emojiOpen = false, this.focusMessage();
        return;
      }
      event.key === "Enter" && !event.shiftKey ? (event.preventDefault(), this.submit()) : event.key === "Escape" && (this.replyingTo !== null || this.editing) && (event.preventDefault(), this.fire("office-chat-cancel", {}));
    }
  }
  pick(event) {
    let input = event.target;
    this.addFiles(Array.from(input.files ?? [])), input.value = "";
  }
  addFiles(files) {
    this.disabled || (this.files = [...this.files, ...files].slice(0, MAX_FILES), this.missingFiles = this.missingFiles.filter(
      (name) => !this.files.some((file) => file.name === name)
    ), this.saveDraft(), this.focusMessage());
  }
  saveDraft() {
    this.fire("office-chat-draft", {
      text: this.value,
      files: [...this.files],
      missingFiles: [...this.missingFiles]
    });
  }
  typingLine() {
    let n = this.typing.slice(0, 3);
    return n.length === 0 ? "" : n.length === 1 ? this.t("composer.typingOne", { name: n[0] }) : this.t("composer.typingMany", { names: n.join(", ") });
  }
  mentionList(options, selected) {
    return options.length === 0 ? nothing : html`<ul
			id="mention-list"
			class="mentions"
			role="listbox"
			aria-label=${this.t("composer.mentionPeople")}
			@mousedown=${(event) => event.preventDefault()}
		>
			${options.map(
      (target, index) => html`<li
						id=${`mention-option-${index}`}
						role="option"
						aria-selected=${String(index === selected)}
						@click=${() => this.chooseMention(target)}
					>
						${target.kind === "user" ? html`<office-ui-avatar
										size="sm"
										name=${target.name}
										seed=${target.id}
									></office-ui-avatar>` : html`<span class="everyone" aria-hidden="true">@</span>`}
						<span class="name">${target.name}</span>
						${target.kind === "user" ? nothing : html`<span class="hint">${this.t(target.kind === "channel" ? "composer.notifyChannel" : "composer.notifyTeam")}</span>`}
					</li>`
    )}
		</ul>`;
  }
  render() {
    let options = this.pickerOptions(), selected = Math.min(this.pickerIndex, options.length - 1), banner = this.editing ? this.t("composer.editing") : this.replyingTo !== null ? this.t("composer.replyingTo", { name: this.replyingTo }) : "";
    return html`
			<div class="typing" aria-live="polite">${this.typingLine()}</div>
			<div
				class="box"
				@dragover=${(event) => {
      event.dataTransfer?.types.includes("Files") && (event.preventDefault(), event.stopPropagation());
    }}
				@drop=${(event) => {
      event.dataTransfer?.files.length && (event.preventDefault(), event.stopPropagation(), this.addFiles([...event.dataTransfer.files]));
    }}
			>
				${this.missingFiles.length ? html`<div role="status">
								${this.t("composer.reattach")}
								<ul>
									${this.missingFiles.map(
      (name) => html`<li>
												${name}<button
													type="button"
													aria-label=${this.t("composer.discardMissing", { name })}
													@click=${() => {
        this.missingFiles = this.missingFiles.filter((item) => item !== name), this.saveDraft();
      }}
												>
													${this.t("composer.discard")}
												</button>
											</li>`
    )}
								</ul>
							</div>` : nothing}
				${banner ? html`<div class="banner">
								<span>${banner}</span>
								<button
									type="button"
									aria-label=${this.t("common.cancel")}
									@click=${() => this.fire("office-chat-cancel", {})}
								>
									${icon("close")}
								</button>
							</div>` : nothing}
				${this.mentionList(options, selected)}
				<textarea
					rows="1"
					aria-label=${this.t("composer.message")}
					aria-keyshortcuts=${this.focusShortcut && !this.disabled ? COMPOSE_SHORTCUT_LABEL : nothing}
					aria-haspopup="listbox"
					aria-controls=${options.length ? "mention-list" : nothing}
					aria-activedescendant=${options.length ? `mention-option-${selected}` : nothing}
					.value=${live(this.value)}
					placeholder=${this.placeholder || this.t("composer.placeholder")}
					?disabled=${this.disabled}
					@input=${this.onInput}
					@paste=${(event) => {
      event.clipboardData?.files.length && (event.preventDefault(), this.addFiles([...event.clipboardData.files]));
    }}
					@keydown=${this.onKeydown}
					@keyup=${(event) => {
      ["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key) && this.syncPicker();
    }}
					@click=${this.syncPicker}
					@blur=${() => this.picker = null}
				></textarea>
				${this.files.length ? html`<ul class="pending">
								${this.files.map(
      (f, i) => html`<li>
											<button
												type="button"
												aria-label=${this.t("people.remove", { name: f.name })}
												@click=${() => {
        this.files = this.files.filter((_, j) => j !== i), this.focusMessage(), this.saveDraft();
      }}
											>
												<span class="file-label" title=${f.name}>${f.name}</span>${icon("close")}
											</button>
										</li>`
    )}
							</ul>` : nothing}
				<div class="bar">
					<button
						type="button"
						title=${this.t("composer.attach")}
						aria-label=${this.t("composer.attach")}
						?disabled=${this.disabled}
						@click=${() => this.renderRoot.querySelector("input[type=file]")?.click()}
					>
						${icon("paperclip")}
					</button>
					<div class="emoji" @keydown=${this.onEmojiKeydown}>
						<button
							type="button"
							title=${this.t("composer.emoji")}
							aria-label=${this.t("composer.emoji")}
							aria-expanded=${String(this.emojiOpen)}
							data-emoji-toggle
							?disabled=${this.disabled}
							@click=${() => this.emojiOpen = !this.emojiOpen}
						>
							${icon("smile")}
						</button>
						${this.emojiOpen ? html`<div class="picker" role="menu">
										${EMOJI.map(
      (e) => html`<button
													type="button"
													role="menuitem"
													@click=${() => {
        let area = this.renderRoot.querySelector("textarea"), start = area?.selectionStart ?? this.value.length, end = area?.selectionEnd ?? start;
        this.value = this.value.slice(0, start) + e + this.value.slice(end), this.updateComplete.then(() => {
          area?.focus({ preventScroll: true }), area?.setSelectionRange(start + e.length, start + e.length);
        }), this.saveDraft(), this.emojiOpen = false, this.renderRoot.querySelector("textarea")?.focus();
      }}
												>
													${e}
												</button>`
    )}
									</div>` : nothing}
					</div>
					<span class="spacer"></span>
					<button
						type="button"
						class="send"
						title=${this.t("composer.send")}
						aria-label=${this.t("composer.sendMessage")}
						?disabled=${!this.canSend}
						@click=${this.submit}
					>
						${icon("send")}
					</button>
				</div>
				<input type="file" multiple hidden @change=${this.pick} />
			</div>
		`;
  }
}, defineChatComposer = definer("office-ui-chat-composer", () => OfficeUiChatComposer);

// raw-css:src/teams/chat-list.css?raw
var chat_list_default = ':host{min-height:0;padding:var(--office-space-2) var(--office-space-5);display:block;overflow:auto}.thread-link{font:inherit;color:var(--office-foreground);background:var(--office-background);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);padding:var(--office-space-2);cursor:pointer;align-self:flex-start}.empty{margin:var(--office-space-6) 0;color:var(--office-teams-text-subtle);text-align:center}.day{align-items:center;gap:var(--office-space-3);margin:var(--office-space-4) 0 var(--office-space-2);color:var(--office-teams-text-subtle);font-size:var(--office-font-size-xs);display:flex}.day:before,.day:after{content:"";height:var(--office-border-width);background:var(--office-teams-divider);flex:1}.msg{column-gap:var(--office-space-3);padding:var(--office-space-0) 0;grid-template-columns:2.3em minmax(0,1fr);display:grid;position:relative}.msg[data-grouped=false]{margin-top:var(--office-teams-message-gap,var(--office-space-3))}.gutter{padding-top:var(--office-space-1)}header{align-items:baseline;gap:var(--office-space-2);margin-bottom:var(--office-space-0);display:flex}.author{font-weight:var(--office-font-weight-bold)}time,.edited,.file-size{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-xs)}.bubble{max-width:min(100%,44em);padding:var(--office-teams-message-padding,var(--office-space-2) var(--office-space-3));border-radius:var(--office-radius-md);background:var(--office-teams-bubble);line-height:var(--office-line-height);overflow-wrap:anywhere;display:inline-block}.text{white-space:pre-wrap}.msg[data-own=true] .bubble{background:var(--office-teams-bubble-own)}.deleted{color:var(--office-teams-text-subtle);font-style:italic}blockquote{margin:0 0 var(--office-space-1);border-inline-start:var(--office-border-width-thick) solid var(--office-teams-brand);color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm);white-space:normal;padding-inline-start:var(--office-space-2)}blockquote strong{color:var(--office-foreground);display:block}.files{gap:var(--office-space-2);margin-top:var(--office-space-2);white-space:normal;flex-wrap:wrap;display:flex}.file{align-items:center;gap:var(--office-space-3);min-width:14em;padding:var(--office-space-2) var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);text-align:start;display:flex}.file:hover{border-color:var(--office-teams-brand)}.badge{border-radius:var(--office-radius);background:var(--office-file-other);width:2.2em;height:2.2em;color:var(--office-call-foreground);font-weight:var(--office-font-weight-bold);place-items:center;display:grid}.badge[data-kind=docx]{background:var(--office-file-docx)}.badge[data-kind=xlsx]{background:var(--office-file-xlsx)}.badge[data-kind=pptx]{background:var(--office-file-pptx)}.badge[data-kind=vsdx]{background:var(--office-file-vsdx)}.meta{display:grid}.reactions{gap:var(--office-space-1);margin-top:var(--office-space-1);flex-wrap:wrap;display:flex}.pill{gap:var(--office-space-1);padding:0 var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-full);background:var(--office-background);font-size:var(--office-font-size-sm);display:inline-flex}.pill[aria-pressed=true]{border-color:var(--office-teams-brand);background:var(--office-teams-brand-subtle)}.toolbar{gap:var(--office-space-0);padding:var(--office-space-0);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-popover);box-shadow:var(--office-shadow-teams);display:none;position:absolute;inset-block-start:calc(-1 * var(--office-space-3));inset-inline-end:0}.msg:hover .toolbar,.msg:focus-within .toolbar{display:flex}.toolbar button{border-radius:var(--office-radius-sm);background:0 0;border:0;place-items:center;min-width:2em;height:2em;display:grid}.toolbar button:hover{background:var(--office-selected)}[data-message-id]:focus-visible{outline:var(--office-focus-width) solid var(--office-ring)}.pin-mark{align-items:center;gap:var(--office-space-1);color:var(--office-teams-brand-ink);font-size:var(--office-font-size-xs);display:inline-flex}.pin-mark svg{width:1em;height:1em}@media (pointer:coarse){.toolbar button{min-width:var(--office-touch-target,44px);height:var(--office-touch-target,44px)}}.mention{color:var(--office-teams-brand-ink);font-weight:600}.mention[data-self=true]{padding:0 var(--office-space-1);border-radius:var(--office-radius);background:var(--office-teams-brand-subtle)}.msg[data-mentions-you=true] .bubble{box-shadow:inset var(--office-border-width-thick) 0 0 var(--office-teams-brand)}.msg[data-highlight=true] .bubble{animation:2.4s ease-out flash}@keyframes flash{0%{background:var(--office-teams-brand-subtle);outline:var(--office-border-width-thick) solid var(--office-teams-brand)}to{outline:var(--office-border-width-thick) solid transparent}}.system{margin:var(--office-space-3) 0;color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm);text-align:center}.meeting-card{align-items:center;gap:var(--office-space-2) var(--office-space-3);min-width:min(22em,100%);margin-top:var(--office-space-2);padding:var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-inline-start:var(--office-border-width-thick) solid var(--office-teams-brand);border-radius:var(--office-radius-md);background:var(--office-background);white-space:normal;grid-template-columns:auto minmax(0,1fr) auto auto;display:grid}.meeting-card[data-gone=true]{color:var(--office-teams-text-subtle);grid-template-columns:auto minmax(0,1fr)}.meeting-icon{border-radius:var(--office-radius);background:var(--office-teams-brand-subtle);width:2.2em;height:2.2em;color:var(--office-teams-brand-ink);place-items:center;display:grid}.meeting-meta{min-width:0;display:grid}.meeting-title{font-weight:var(--office-font-weight-bold)}.meeting-time{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm)}.meeting-open,.meeting-join{padding:var(--office-space-1) var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);color:inherit;font:inherit;cursor:pointer}.meeting-join{background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);border-color:#0000}.meeting-join:hover{background:var(--office-teams-brand-hover)}@media (width<=40em){.meeting-card{grid-template-columns:auto minmax(0,1fr)}.meeting-open,.meeting-join{grid-column:1/-1;min-height:2.75em}}@media (forced-colors:active){.pill[aria-pressed=true]{forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}}';

// src/teams/chat-list.ts
var QUICK_REACTIONS = ["\u{1F44D}", "\u2764\uFE0F", "\u{1F602}", "\u{1F62E}", "\u{1F622}", "\u{1F389}"], KIND_LETTER = {
  docx: "W",
  xlsx: "X",
  pptx: "P",
  vsdx: "V",
  other: "F"
}, GROUP_MS = 5 * 6e4, OfficeUiChatList = class extends TeamsElement {
  static styles = withStyles(chat_list_default);
  static properties = {
    messages: { attribute: false },
    selfId: { type: String, attribute: "self-id" },
    replyCounts: { attribute: false },
    pinnedIds: { attribute: false },
    highlightId: { type: String, attribute: "highlight-id" },
    meetings: { attribute: false },
    moderator: { type: Boolean }
  };
  stickToBottom = true;
  constructor() {
    super(), this.messages = [], this.selfId = "", this.replyCounts = {}, this.pinnedIds = [], this.highlightId = "", this.meetings = {}, this.moderator = false;
  }
  connectedCallback() {
    super.connectedCallback(), this.setAttribute("role", "log"), this.setAttribute("aria-live", "polite"), this.addEventListener("keydown", this.handleMessageKey), this.addEventListener("scroll", () => {
      this.stickToBottom = this.scrollHeight - this.scrollTop - this.clientHeight < 64;
    });
  }
  /** Focus the most recent message, or the first message in the given sibling direction. */
  focusMessage(start = this.renderRoot.lastElementChild, direction = "previousElementSibling") {
    for (let row = start; row; row = row[direction])
      if (!(!(row instanceof HTMLElement) || !row.hasAttribute("data-message-id")))
        return row.focus({ preventScroll: true }), this.shadowRoot?.activeElement !== row ? false : (row.scrollIntoView?.({ block: "nearest" }), true);
    return false;
  }
  handleMessageKey = (event) => {
    let direction = event.key === "ArrowUp" ? "previousElementSibling" : event.key === "ArrowDown" ? "nextElementSibling" : void 0;
    if (!direction || event.defaultPrevented || event.isComposing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey)
      return;
    let row = event.composedPath()[0];
    !(row instanceof HTMLElement) || !row.hasAttribute("data-message-id") || this.focusMessage(row[direction], direction) && event.preventDefault();
  };
  hostLabel() {
    return this.t("chat.messages");
  }
  updated() {
    this.stickToBottom && (this.scrollTop = this.scrollHeight);
  }
  render() {
    if (this.messages.length === 0) return html`<p class="empty">${this.t("chat.empty")}</p>`;
    let now = Date.now(), byId = new Map(this.messages.map((m) => [m.id, m])), rows = [], previous, previousDay;
    for (let m of this.messages) {
      if (m.system && !m.deleted) {
        rows.push(html`<div class="system" data-message-id=${m.id} tabindex="-1">${m.text}</div>`), previous = void 0, previousDay = void 0;
        continue;
      }
      let day = dayLabel(m.ts, now, this.locale), sameDay = previousDay === day;
      sameDay || rows.push(html`<div class="day"><span>${day}</span></div>`);
      let grouped = previous !== void 0 && previous.authorId === m.authorId && m.ts - previous.ts < GROUP_MS && !m.replyTo && sameDay;
      rows.push(this.message(m, grouped, byId.get(m.replyTo ?? ""))), previous = m, previousDay = day;
    }
    return html`${rows}`;
  }
  message(m, grouped, parent) {
    let own = m.authorId === this.selfId, reactions = Object.entries(m.reactions ?? {}).filter(([, users]) => users.length > 0);
    return html`
			<article
				class="msg"
				tabindex="-1"
				data-message-id=${m.id}
				data-own=${String(own)}
				data-highlight=${String(m.id === this.highlightId)}
				data-grouped=${String(grouped)}
				data-mentions-you=${String(!m.deleted && mentionsUser(m, this.selfId) && !own)}
			>
				<div class="gutter">
					${grouped ? nothing : html`<office-ui-avatar name=${m.authorName} seed=${m.authorId}></office-ui-avatar>`}
				</div>
				<div class="body">
					${grouped ? nothing : html`<header>
									<span class="author">${m.authorName}</span>
									<time>${formatTime(m.ts, this.locale)}</time>
								</header>`}
					${this.pinMark(m)}
					<div class="bubble">
						${parent ? html`<blockquote>
										<strong>${parent.authorName}</strong
										>${parent.deleted ? this.t("chat.deleted") : parent.text.slice(0, 120)}
									</blockquote>` : nothing}
						${m.deleted ? html`<span class="deleted">${this.t("chat.deleted")}</span>` : html`<span class="text">${this.body(m)}</span>${m.editedAt ? html` <span class="edited">${this.t("chat.edited")}</span>` : nothing}`}
						${!m.deleted && m.meetingId ? this.meetingCard(m.meetingId) : nothing}
						${!m.deleted && m.attachments?.length ? this.files(m.attachments) : nothing}
						${!m.deleted && m.tabId ? html`<button class="thread-link" type="button" @click=${() => this.fire("office-chat-open-tab", { tabId: m.tabId })}>${this.t("chat.openTab")}</button>` : nothing}
					</div>
					${!m.deleted && reactions.length ? html`<div class="reactions">
									${reactions.map(
      ([emoji, users]) => html`
											<button
												type="button"
												class="pill"
												aria-pressed=${String(users.includes(this.selfId))}
												aria-label=${`${emoji} ${users.length}`}
												@click=${() => this.fire("office-chat-react", { messageId: m.id, emoji })}
											>
												<span>${emoji}</span><span>${users.length}</span>
											</button>
										`
    )}
								</div>` : nothing}
					${m.deleted ? nothing : this.toolbar(m, own)}
					${this.replyCounts[m.id] === void 0 ? nothing : html`<button type="button" class="thread-link" @click=${() => this.fire("office-chat-thread", { messageId: m.id })}>${this.tn("chat.replies", this.replyCounts[m.id])}</button>`}
				</div>
			</article>
		`;
  }
  /** Plain runs and highlighted mentions (the name without its `@`, as in Teams), with no whitespace between them. */
  body(m) {
    return mentionSegments(m.text, m.mentions).map(
      (segment) => segment.mention ? html`<span
						class="mention"
						data-self=${String(segment.mention.kind !== "user" || segment.mention.id === this.selfId)}
						>${segment.text.slice(1)}</span
					>` : segment.text
    );
  }
  meetingCard(meetingId) {
    let card = this.meetings[meetingId];
    return card ? html`<div class="meeting-card">
			<span class="meeting-icon">${icon("calendar")}</span>
			<span class="meeting-meta">
				<span class="meeting-title">${card.title}</span>
				<span class="meeting-time">${formatWhen(card.start, card.end, this.locale)}</span>
			</span>
			<button
				type="button"
				class="meeting-open"
				@click=${() => this.fire("office-chat-meeting", { meetingId, action: "open" })}
			>
				${this.t("chat.meetingDetails")}
			</button>
			<button
				type="button"
				class="meeting-join"
				@click=${() => this.fire("office-chat-meeting", { meetingId, action: "join" })}
			>
				${this.t(card.live ? "call.joinNow" : "call.join")}
			</button>
		</div>` : html`<div class="meeting-card" data-gone="true">
				<span class="meeting-icon">${icon("calendar")}</span>
				<span class="meeting-meta">
					<span class="meeting-title">${this.t("chat.meetingGone")}</span>
				</span>
			</div>`;
  }
  toolbar(m, own) {
    return html`
			<div class="toolbar" role="toolbar" aria-label=${this.t("chat.messageActions")}>
				${QUICK_REACTIONS.slice(0, 4).map(
      (emoji) => html`<button
							type="button"
							aria-label=${this.t("chat.react", { emoji })}
							aria-pressed=${String(m.reactions?.[emoji]?.includes(this.selfId) ?? false)}
							@click=${() => this.fire("office-chat-react", { messageId: m.id, emoji })}
						>
							${emoji}
						</button>`
    )}
				<button
					type="button"
					data-action="reply"
					title=${this.t("chat.reply")}
					aria-label=${this.t("chat.reply")}
					@click=${() => this.fire("office-chat-reply", { messageId: m.id })}
				>
					${icon("reply")}
				</button>
				${this.pinButton(m)}
				${own ? html`<button
									type="button"
									title=${this.t("common.edit")}
									aria-label=${this.t("common.edit")}
									@click=${() => this.fire("office-chat-edit", { messageId: m.id })}
								>
									${icon("pencil")}
								</button>
								<button
									type="button"
									title=${this.t("chat.delete")}
									aria-label=${this.t("chat.delete")}
									@click=${() => this.fire("office-chat-delete", { messageId: m.id })}
								>
									${icon("trash")}
								</button>` : this.moderator && !m.system ? html`<button
									type="button"
									data-action="hide"
									title=${this.t("chat.hide")}
									aria-label=${this.t("chat.hide")}
									@click=${() => this.fire("office-chat-delete", { messageId: m.id, moderation: true })}
								>
									${icon("trash")}
								</button>` : nothing}
			</div>
		`;
  }
  pinMark(m) {
    return !m.deleted && this.pinnedIds.includes(m.id) ? html`<span class="pin-mark">${icon("pin")} ${this.t("chat.pinned")}</span>` : nothing;
  }
  pinButton(m) {
    let pinned = this.pinnedIds.includes(m.id), label = this.t(pinned ? "chat.unpin" : "chat.pin");
    return html`<button
			type="button"
			title=${label}
			aria-label=${label}
			aria-pressed=${String(pinned)}
			@click=${() => this.fire(pinned ? "office-chat-unpin" : "office-chat-pin", { messageId: m.id })}
		>
			${icon("pin")}
		</button>`;
  }
  files(files) {
    return html`<div class="files">
			${files.map(
      (a) => html`
					<button
						type="button"
						class="file"
						aria-label=${this.t("chat.openFile", { name: a.name })}
						@click=${() => this.fire("office-chat-open-file", { attachment: a })}
					>
						<span class="badge" data-kind=${a.kind}>${KIND_LETTER[a.kind]}</span>
						<span class="meta">
							<span class="file-name">${a.name}</span>
							<span class="file-size"
								>${a.kind.toUpperCase()} ${formatSize(a.size, this.locale)}</span
							>
						</span>
					</button>
				`
    )}
		</div>`;
  }
}, defineChatList = definer("office-ui-chat-list", () => OfficeUiChatList);

// raw-css:src/teams/chat-sidebar.css?raw
var chat_sidebar_default = ':host{display:block;overflow:auto}header{padding:var(--office-space-3) var(--office-space-3) var(--office-space-2) var(--office-space-4);justify-content:space-between;align-items:center;display:flex}h2{font-size:var(--office-font-size-lg);margin:0}.new{border-radius:var(--office-radius-md);width:2.2em;height:2.2em;color:var(--office-teams-brand-ink);background:0 0;border:0;place-items:center;display:grid}.new:hover{background:var(--office-selected)}ul{padding:0 var(--office-space-2);margin:0;list-style:none}.empty{margin:var(--office-space-4);color:var(--office-teams-text-subtle)}.row{align-items:center;gap:var(--office-space-3);width:100%;padding:var(--office-space-2) var(--office-space-3);border-radius:var(--office-radius);color:var(--office-teams-text-subtle);text-align:start;background:0 0;border:0;display:flex;position:relative}.row:hover{background:var(--office-selected)}.row[aria-current=true]{background:var(--office-teams-brand-subtle);color:var(--office-foreground)}.row[aria-current=true]:before{content:"";width:var(--office-space-1);border-radius:var(--office-radius-full);background:var(--office-teams-brand);position:absolute;inset-block:20%;inset-inline-start:0}.group{border-radius:var(--office-radius-full);background:var(--office-teams-bubble);width:2.3em;height:2.3em;color:var(--office-teams-brand-ink);flex:none;place-items:center;display:grid}.text{flex:1;min-width:0;display:grid}.line{align-items:baseline;gap:var(--office-space-2);display:flex}.title{min-width:0;color:var(--office-foreground);text-overflow:ellipsis;white-space:nowrap;flex:1;overflow:hidden}time{font-size:var(--office-font-size-xs)}.preview{font-size:var(--office-font-size-sm);text-overflow:ellipsis;white-space:nowrap;overflow:hidden}.row[data-unread=true] .title,.row[data-unread=true] .preview{color:var(--office-foreground);font-weight:var(--office-font-weight-bold)}.live{color:var(--office-call-live);display:grid}.count{min-width:1.6em;padding:0 var(--office-space-1);border-radius:var(--office-radius-full);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);font-size:var(--office-font-size-xs);text-align:center;line-height:1.6}@media (pointer:coarse){.new,.row{min-width:var(--office-touch-target,44px);min-height:var(--office-touch-target,44px)}}@media (forced-colors:active){.row[aria-current=true]{forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}.row[aria-current=true]:before{background:highlight}}';

// src/teams/chat-sidebar.ts
function stamp(ts, locale) {
  return ts ? dayKind(ts) === "today" ? formatTime(ts, locale) : new Date(ts).toLocaleDateString(teamsI18n(locale).intl, { month: "short", day: "numeric" }) : "";
}
var OfficeUiChatSidebar = class extends TeamsElement {
  static styles = withStyles(chat_sidebar_default);
  static properties = {
    chats: { attribute: false },
    selectedId: { type: String, attribute: "selected-id" }
  };
  constructor() {
    super(), this.chats = [], this.selectedId = "";
  }
  render() {
    return html`
			<header>
				<h2>${this.t("rail.chat")}</h2>
				<button
					class="new"
					type="button"
					title=${this.t("chat.new")}
					aria-label=${this.t("chat.new")}
					@click=${() => this.fire("office-chat-new", {})}
				>
					${icon("plus")}
				</button>
			</header>
			${this.chats.length === 0 ? html`<p class="empty">${this.t("chat.none")}</p>` : html`<ul>
							${this.chats.map((c) => this.row(c))}
						</ul>`}
		`;
  }
  row(c) {
    let other = c.kind === "direct" ? c.members.find((m) => !m.self) : void 0, preview = c.lastMessage ? c.lastMessage.system ? c.lastMessage.text : c.lastMessage.mine ? this.t("chat.previewYou", { text: c.lastMessage.text }) : c.kind === "direct" ? c.lastMessage.text : this.t("chat.previewAuthor", {
      author: c.lastMessage.authorName,
      text: c.lastMessage.text
    }) : this.t("chat.noMessagesPreview");
    return html`
			<li>
				<button
					class="row"
					type="button"
					aria-current=${c.id === this.selectedId ? "true" : "false"}
					data-unread=${c.unread ? "true" : "false"}
					@click=${() => this.fire("office-chat-select", { id: c.id })}
				>
					${other ? html`<office-ui-avatar
									name=${other.name}
									seed=${other.id}
									presence=${other.availability}
								></office-ui-avatar>` : html`<span class="group" aria-hidden="true"
									>${icon(c.meetingId ? "calendar" : "users")}</span
								>`}
					<span class="text">
						<span class="line">
							<span class="title">${c.title}</span>
							<time>${stamp(c.ts, this.locale)}</time>
						</span>
						<span class="preview">${preview}</span>
					</span>
					${c.live ? html`<span class="live" title=${this.t("call.inProgress")}>${icon("video")}</span>` : nothing}
					${c.unread ? html`<span
									class="count"
									aria-label=${this.t("chat.unreadCount", { count: c.unread })}
									>${c.unread > 99 ? "99+" : c.unread}</span
								>` : nothing}
				</button>
			</li>
		`;
  }
}, defineChatSidebar = definer("office-ui-chat-sidebar", () => OfficeUiChatSidebar);

// raw-css:src/teams/people-picker.css?raw
var people_picker_default = ":host{gap:var(--office-space-2);min-width:0;display:grid}input[type=search]{box-sizing:border-box;min-width:0;padding:var(--office-space-3);font:inherit;color:inherit;background:var(--office-field-background);border:var(--office-border-width) solid var(--office-field-border);border-radius:var(--office-radius-md)}.chips,.list{margin:0;padding:0;list-style:none}.chips{gap:var(--office-space-1);flex-wrap:wrap;display:flex}.chip{padding:var(--office-space-1) var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-full);background:var(--office-teams-brand-subtle);color:inherit;font:inherit;cursor:pointer}.list{border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);max-height:14em;overflow:auto}.list label{align-items:center;gap:var(--office-space-3);padding:var(--office-space-2) var(--office-space-3);cursor:pointer;display:flex}.list label:hover{background:var(--office-selected)}.name{text-overflow:ellipsis;white-space:nowrap;min-width:0;overflow:hidden}.none{color:var(--office-teams-text-subtle);margin:0}@media (pointer:coarse){.list label,.chip{min-height:var(--office-touch-target,44px)}}";

// src/teams/people-picker.ts
var OfficeUiPeoplePicker = class extends TeamsElement {
  static styles = withStyles(people_picker_default);
  static properties = {
    contacts: { attribute: false },
    selected: { attribute: false },
    exclude: { attribute: false },
    label: { type: String },
    query: { state: true }
  };
  constructor() {
    super(), this.contacts = [], this.selected = [], this.exclude = [], this.label = "", this.query = "";
  }
  toggle(id) {
    let next = this.selected.includes(id) ? this.selected.filter((s) => s !== id) : [...this.selected, id];
    this.fire("office-people-change", { selected: next });
  }
  removeChosen(id) {
    this.toggle(id), this.renderRoot.querySelector('input[type="search"]')?.focus();
  }
  render() {
    let q = this.query.trim().normalize().toLocaleLowerCase(), offered = this.contacts.filter(
      (c) => !this.exclude.includes(c.id) && (!q || c.name.normalize().toLocaleLowerCase().includes(q))
    ), chosen = this.contacts.filter((c) => this.selected.includes(c.id)), label = this.label || this.t("people.label");
    return html`
			${chosen.length ? html`<ul class="chips" aria-label=${this.t("people.selected")}>
							${chosen.map(
      (c) => html`<li>
										<button
											type="button"
											class="chip"
											aria-label=${this.t("people.remove", { name: c.name })}
											@click=${() => this.removeChosen(c.id)}
										>
											${c.name} <span aria-hidden="true">×</span>
										</button>
									</li>`
    )}
						</ul>` : nothing}
			<input
				type="search"
				placeholder=${this.t("people.search")}
				aria-label=${this.t("people.search")}
				.value=${this.query}
				@input=${(e) => this.query = e.target.value}
			/>
			${offered.length === 0 ? html`<p class="none">
							${this.contacts.length === 0 ? this.t("people.nobodyElse") : this.t("people.noMatch")}
						</p>` : html`<ul class="list" role="group" aria-label=${label}>
							${offered.map(
      (c) => html`<li>
										<label>
											<input
												type="checkbox"
												.checked=${this.selected.includes(c.id)}
												@change=${() => this.toggle(c.id)}
											/>
											<office-ui-avatar
												size="sm"
												name=${c.name}
												seed=${c.id}
												presence=${c.availability}
											></office-ui-avatar>
											<span class="name">${c.name}</span>
										</label>
									</li>`
    )}
						</ul>`}
		`;
  }
}, definePeoplePicker = definer("office-ui-people-picker", () => OfficeUiPeoplePicker);

// raw-css:src/teams/prejoin.css?raw
var prejoin_default = ':host{padding:var(--office-space-5);background:var(--office-teams-panel);place-items:center;display:grid}.card{border-radius:var(--office-radius-lg);background:var(--office-background);width:min(60em,100%);box-shadow:var(--office-shadow-teams);grid-template-columns:minmax(0,3fr) minmax(16em,2fr);display:grid;overflow:hidden}.stage{place-content:center;justify-items:center;gap:var(--office-space-3);background:var(--office-call-background);min-height:18em;color:var(--office-call-muted-foreground);display:grid;position:relative}.stage video{object-fit:cover;width:100%;height:100%;position:absolute;inset:0;transform:scaleX(-1)}.panel{gap:var(--office-space-3);padding:var(--office-space-5);flex-direction:column;display:flex}h2{font-size:var(--office-font-size-lg);margin:0}.for{color:var(--office-teams-text-subtle);margin:0}.switch{padding:var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);cursor:pointer;justify-content:space-between;align-items:center;display:flex;position:relative}.what{align-items:center;gap:var(--office-space-2);display:inline-flex}.switch input{opacity:0;cursor:pointer;margin:0;position:absolute;inset:0}.track{border-radius:var(--office-radius-full);background:var(--office-border);width:2.6em;height:1.4em;transition:background var(--office-duration-fast);position:relative}.track:after{content:"";background:var(--office-background);width:1em;height:1em;transition:transform var(--office-duration-fast);border-radius:50%;position:absolute;inset-block-start:.2em;inset-inline-start:.2em}.switch input:checked~.track{background:var(--office-teams-brand)}.switch input:checked~.track:after{transform:translate(1.2em)}.switch:has(input:focus-visible){outline:var(--office-focus-width) solid var(--office-ring)}.actions{justify-content:flex-end;gap:var(--office-space-2);margin-top:auto;display:flex}.actions button{padding:var(--office-space-2) var(--office-space-5);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);font-weight:var(--office-font-weight-bold)}.actions .join{background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);border-color:#0000}.actions .join:hover:not(:disabled){background:var(--office-teams-brand-hover)}.actions button:disabled{opacity:.6;cursor:wait}@media (width<=767px){.card{grid-template-columns:1fr}}@media (forced-colors:active){.switch input:checked~.track{forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}}';

// src/teams/prejoin.ts
var OfficeUiPrejoin = class extends TeamsElement {
  static styles = withStyles(prejoin_default);
  static properties = {
    heading: { type: String },
    name: { type: String },
    preview: { attribute: false },
    audio: { type: Boolean },
    video: { type: Boolean },
    busy: { type: Boolean }
  };
  constructor() {
    super(), this.heading = "", this.name = "", this.preview = null, this.audio = true, this.video = true, this.busy = false;
  }
  toggle(label, glyph, on, key) {
    return html`
			<label class="switch">
				<span class="what">${icon(glyph)} ${label}</span>
				<input
					type="checkbox"
					role="switch"
					.checked=${on}
					aria-label=${label}
					@change=${(e) => this.fire("office-prejoin-change", { [key]: e.target.checked })}
				/>
				<span class="track" aria-hidden="true"></span>
			</label>
		`;
  }
  render() {
    let showVideo = this.video && this.preview;
    return html`
			<section class="card">
				<div class="stage">
					${showVideo ? html`<video
									autoplay
									playsinline
									muted
									.muted=${ true}
									.srcObject=${this.preview}
								></video>` : html`<office-ui-avatar size="xl" name=${this.name}></office-ui-avatar>
									<p>${this.t(this.video ? "prejoin.startingCamera" : "prejoin.cameraOff")}</p>`}
				</div>
				<div class="panel">
					<h2>${this.t("prejoin.title")}</h2>
					<p class="for">${this.heading}</p>
					${this.toggle(this.t("prejoin.camera"), this.video ? "video" : "videoOff", this.video, "video")}
					${this.toggle(this.t("prejoin.microphone"), this.audio ? "mic" : "micOff", this.audio, "audio")}
					<div class="actions">
						<button
							type="button"
							class="cancel"
							@click=${() => this.fire("office-prejoin-cancel", {})}
						>
							${this.t("common.cancel")}
						</button>
						<button
							type="button"
							class="join"
							?disabled=${this.busy}
							@click=${() => this.fire("office-prejoin-join", {})}
						>
							${this.t(this.busy ? "prejoin.joining" : "call.joinNow")}
						</button>
					</div>
					${nothing}
				</div>
			</section>
		`;
  }
}, definePrejoin = definer("office-ui-prejoin", () => OfficeUiPrejoin);
var exact = (text) => new RegExp(`^${text.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")}$`, "u"), RULES = [
  [exact("That person is not available to chat with"), "core.personUnavailable"],
  [exact("Pick at least one person"), "core.pickPerson"],
  [exact("The chat could not be created"), "core.chatNotCreated"],
  [
    exact("The meeting needs a title and an end after its start (24 hours at most)"),
    "core.meetingInvalid"
  ],
  [exact("Only the organizer can change a meeting"), "core.organizerChange"],
  [exact("Only the organizer can cancel a meeting"), "core.organizerCancel"],
  [
    exact("Only the organizer can cancel an occurrence of a meeting"),
    "core.organizerCancelOccurrence"
  ],
  [
    exact("Only the organizer can change an occurrence of a meeting"),
    "core.organizerChangeOccurrence"
  ],
  [exact("Camera unavailable"), "core.cameraUnavailable"],
  [
    exact("Reattach or discard the missing draft attachments before sending"),
    "core.reattachDrafts"
  ],
  [exact("The edit was not applied; the draft was retained"), "core.editNotApplied"],
  [exact("Message send canceled. The message was saved in Drafts."), "core.sendCanceled"],
  [
    /^Message was not sent: (.*)\. Saved in Drafts\.$/su,
    "core.sendFailed",
    (m) => ({ reason: m[1] ?? "" })
  ],
  [exact("This message cannot be pinned"), "core.cannotPin"],
  [exact("Could not open the file"), "core.openFailed"],
  [exact("This meeting is not available"), "core.meetingUnavailable"],
  [exact("The channel is no longer available"), "core.channelGone"],
  [
    exact("The channel is no longer available; the uploaded files were not shared"),
    "core.channelGoneUploaded"
  ],
  [exact("Configure file storage before sharing files"), "core.configureStorage"],
  [exact("Configure file storage before sharing attachments"), "core.configureStorage"],
  [exact("The files could not be shared"), "core.filesNotShared"],
  [/^Choose between 1 and (\d+) files$/u, "core.chooseFiles", (m) => ({ max: m[1] ?? "" })],
  [exact("Enter a workbook name"), "core.workbookName"],
  [/^Upload failed \((\d+)\)$/u, "core.uploadFailed", (m) => ({ status: m[1] ?? "" })],
  [exact("Server returned an invalid file URL"), "core.invalidFileUrl"],
  [exact("This file cannot be saved to the channel"), "core.cannotSaveFile"],
  [exact("The file could not be uploaded"), "core.fileNotUploaded"],
  [/^Could not load content \((\d+)\)$/u, "core.loadFailed", (m) => ({ status: m[1] ?? "" })],
  [exact("Content streaming is unavailable"), "core.streamingUnavailable"],
  [exact("Content is too large to preview"), "core.tooLarge"],
  [exact("The file is no longer available"), "core.fileGone"],
  [/^Call is full \((\d+) participants\)$/u, "core.callFull", (m) => ({ max: m[1] ?? "" })],
  [/^Link failed \((\d+)\)$/u, "core.linkFailed", (m) => ({ status: m[1] ?? "" })]
];
function localizeCoreText(text, i18n) {
  if (i18n.locale === "en") return text;
  let shared = translateCollabText(text, i18n.locale);
  if (shared !== text) return shared;
  for (let [pattern, key, params] of RULES) {
    let match = pattern.exec(text);
    if (match) return i18n.t(key, params?.(match));
  }
  return text;
}
function localizeDefaultChannel(state, i18n) {
  if (i18n.locale === "en") return state;
  let shown = (channel2) => {
    if (channel2.id !== DEFAULT_CHANNEL.id) return channel2;
    let name = channel2.name === DEFAULT_CHANNEL.name ? i18n.t("channel.defaultName") : channel2.name, topic = channel2.topic === DEFAULT_CHANNEL.topic ? i18n.t("channel.defaultTopic") : channel2.topic;
    return name === channel2.name && topic === channel2.topic ? channel2 : { ...channel2, name, topic };
  }, channels = state.channels.map(shown), channel = state.channel && shown(state.channel);
  return channel === state.channel && channels.every((entry, i) => entry === state.channels[i]) ? state : { ...state, channels, channel };
}
var TeamsController = class {
  constructor(host, onNotice, onNotification = () => {
  }, i18n) {
    this.host = host;
    this.onNotice = onNotice;
    this.onNotification = onNotification;
    this.i18n = i18n;
    host.addController(this);
  }
  host;
  onNotice;
  onNotification;
  i18n;
  client = null;
  raw = null;
  shown;
  off = [];
  /** Hosts and bindings that follow the state across client restarts (`subscribe`). */
  listeners = /* @__PURE__ */ new Set();
  flush = () => this.client?.flushStorage();
  /** The client's state as the host shows it (see `localizeDefaultChannel`). */
  get state() {
    let raw = this.raw, i18n = this.i18n?.();
    return !raw || !i18n ? raw : ((this.shown?.raw !== raw || this.shown.i18n !== i18n) && (this.shown = { raw, i18n, state: localizeDefaultChannel(raw, i18n) }), this.shown.state);
  }
  /**
   * Calls `listener` after every state change, and when a client starts or stops, for as long as
   * the host lives: one subscription follows every client the host creates. Returns the unsubscribe.
   */
  subscribe(listener) {
    return this.listeners.add(listener), () => this.listeners.delete(listener);
  }
  changed() {
    for (let listener of [...this.listeners]) listener();
  }
  start(options) {
    this.teardown();
    let client = createTeamsClient(options);
    this.client = client, this.raw = client.getState(), this.off = [
      client.subscribe(() => {
        this.raw = client.getState(), this.host.requestUpdate(), this.changed();
      }),
      client.on("notice", this.onNotice),
      client.on("notification", this.onNotification)
    ], this.host.requestUpdate(), this.changed();
  }
  stop() {
    this.teardown() && this.changed();
  }
  /** Destroys the client; says whether there was one. */
  teardown() {
    for (let fn of this.off.splice(0)) fn();
    let had = this.client !== null;
    return this.client?.destroy(), this.client = null, this.raw = null, had;
  }
  hostDisconnected() {
    globalThis.removeEventListener("pagehide", this.flush), this.stop();
  }
  hostConnected() {
    globalThis.addEventListener("pagehide", this.flush);
  }
};

// src/teams/app/dialogs.ts
function confirmTeams({ t, host }, message, options = {}) {
  return confirmDialog({
    title: t("dialog.confirmTitle"),
    message,
    confirmLabel: t(options.confirmKey ?? "common.ok"),
    cancelLabel: t("common.cancel"),
    tone: options.danger ? "danger" : "default",
    host
  });
}
async function promptTeamsName({ t, host }, message, defaultValue) {
  return (await promptDialog({
    title: t("dialog.inputTitle"),
    message,
    defaultValue,
    confirmLabel: t("common.ok"),
    cancelLabel: t("common.cancel"),
    host
  }))?.trim() || null;
}

// raw-css:src/teams/app/content-preview.css?raw
var content_preview_default = ":host{flex:1;min-width:0;min-height:0;display:flex}section{flex-direction:column;flex:1;min-width:0;min-height:0;display:flex}header{align-items:center;gap:var(--office-space-3);padding:var(--office-space-3);border-bottom:var(--office-border-width) solid var(--office-teams-divider);flex-wrap:wrap;display:flex}h2{overflow-wrap:anywhere;flex:1;margin:0;font-size:1em}h2:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}button,a{font:inherit;color:var(--office-foreground)}button{padding:var(--office-space-2);background:var(--office-background);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);cursor:pointer}article{padding:var(--office-space-4);overflow:auto}pre{white-space:pre-wrap;overflow-wrap:anywhere;padding:var(--office-space-3);background:var(--office-background)}blockquote{border-inline-start:var(--office-space-1) solid var(--office-teams-divider);padding-inline-start:var(--office-space-3)}.markdown-table{max-width:100%;margin-block:var(--office-space-3);overflow-x:auto}.markdown-table:focus-visible{outline:var(--office-border-width) solid var(--office-foreground)}table{border-collapse:collapse;min-width:100%}th,td{padding:var(--office-space-2) var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider)}th{background:var(--office-background)}[data-align=left]{text-align:left}[data-align=center]{text-align:center}[data-align=right]{text-align:right}.task-list{list-style:none}.task-list input{margin-inline-end:var(--office-space-2)}.heading{margin-block:var(--office-space-3);font-size:1.3em;font-weight:700}p[role],.hint{padding-inline:var(--office-space-3)}iframe,docx-editor,xlsx-editor,visio-viewer,teams-presentation-preview{border:0;flex:1;width:100%;min-height:0;display:block}iframe{background:var(--office-background)}teams-presentation-preview{display:flex}";
function workbookActions(state, actions, i18n = teamsI18n()) {
  let { t } = i18n;
  return html`<button type="button" ?disabled=${state.saving} @click=${actions.toggle}>
			${t(state.editing ? "workbook.view" : "workbook.edit")}
		</button>
		<button type="button" ?disabled=${state.saving} @click=${actions.download}>
			${t("workbook.download")}
		</button>
		${state.canShare ? html`<button type="button" ?disabled=${state.saving || !state.editing} @click=${actions.share}>${t(state.saving ? "workbook.saving" : "workbook.saveToChannel")}</button>` : nothing}
		${state.saving ? html`<button type="button" @click=${actions.cancel}>${t("workbook.cancelSave")}</button>` : nothing}`;
}
function inline(text, base) {
  return markdownInline(text, base).map((token) => token.kind === "strong" ? html`<strong>${token.text}</strong>` : token.kind === "emphasis" ? html`<em>${token.text}</em>` : token.kind === "code" ? html`<code>${token.text}</code>` : token.kind === "link" ? html`<a href=${token.url} target="_blank" rel="noopener noreferrer"
				>${token.text}</a
			>` : token.text);
}
function markdownPreview(source, base, i18n = teamsI18n()) {
  let blocks = markdownBlocks(source);
  return blocks.map((block, index) => {
    if (block.kind === "list") {
      let ordered = block.ordinal !== void 0, sameList = (i) => blocks[i]?.kind === "list" && blocks[i]?.ordinal !== void 0 === ordered;
      if (sameList(index - 1)) return nothing;
      let end = index + 1;
      for (; sameList(end); ) end++;
      let items = blocks.slice(index, end).map(
        (item) => html`<li class=${item.checked === void 0 ? "" : "task-list"}>
							${item.checked === void 0 ? nothing : html`<input type="checkbox" aria-label=${item.text} ?checked=${item.checked} disabled />`}${inline(item.text, base)}
						</li>`
      );
      return ordered ? html`<ol start=${block.ordinal}>
						${items}
					</ol>` : html`<ul>
						${items}
					</ul>`;
    }
    if (block.kind === "code") return html`<pre><code>${block.text}</code></pre>`;
    if (block.kind === "table" && block.table) {
      let table = block.table;
      return html`<div
				class="markdown-table"
				tabindex="0"
				role="region"
				aria-label=${i18n.t("preview.markdownTable")}
			>
				<table>
					<thead>
						<tr>
							${table.headers.map((cell, column) => html`<th scope="col" data-align=${table.align[column] ?? "left"}>${inline(cell, base)}</th>`)}
						</tr>
					</thead>
					<tbody>
						${table.rows.map(
        (row) => html`<tr>
									${row.map((cell, column) => html`<td data-align=${table.align[column] ?? "left"}>${inline(cell, base)}</td>`)}
								</tr>`
      )}
					</tbody>
				</table>
			</div>`;
    }
    let text = inline(block.text, base);
    return block.kind === "quote" ? html`<blockquote>${text}</blockquote>` : block.kind === "heading" ? html`<div role="heading" aria-level=${block.level} class="heading">${text}</div>` : html`<p>${text}</p>`;
  });
}

// src/teams/app/content-preview.ts
var TeamsContentPreview = class extends TeamsLitElement {
  static styles = unsafeCSS(withTokens(content_preview_default));
  static properties = {
    detail: { attribute: false },
    focusHeadingOnOpen: { attribute: false },
    embeds: { attribute: false },
    saveCopy: { attribute: false },
    editing: { state: true },
    dirty: { state: true },
    saving: { state: true },
    saveError: { state: true },
    saved: { state: true },
    downloaded: { state: true },
    status: { state: true },
    text: { state: true },
    frame: { state: true },
    native: { state: true },
    error: { state: true }
  };
  revision = 0;
  saveAbort;
  beforeUnload = (event) => {
    this.commitPendingEdit(), (this.dirty || this.saving) && (event.preventDefault(), event.returnValue = "");
  };
  abort;
  retryable = false;
  constructor() {
    super(), this.detail = null, this.focusHeadingOnOpen = false, this.embeds = {}, this.saveCopy = void 0, this.editing = false, this.dirty = false, this.saving = false, this.saveError = "", this.saved = false, this.downloaded = false, this.status = "loading", this.text = "", this.frame = null, this.native = null, this.error = "";
  }
  updated(changed) {
    changed.has("detail") && this.detail && this.focusHeadingOnOpen && this.renderRoot.querySelector("h2")?.focus(), (changed.has("detail") || changed.has("embeds")) && this.load();
  }
  disconnectedCallback() {
    this.saveAbort?.abort(), this.abort?.abort(), this.ownerDocument.defaultView?.removeEventListener("beforeunload", this.beforeUnload), super.disconnectedCallback();
  }
  connectedCallback() {
    super.connectedCallback(), this.ownerDocument.defaultView?.addEventListener("beforeunload", this.beforeUnload), this.hasUpdated && this.load();
  }
  /** Called by the workspace before replacing this pane. */
  canLeave(retry) {
    return this.saving ? (this.saveError = this.t("preview.waitSave"), false) : this.commitPendingEdit() ? this.dirty ? (confirmTeams(
      { t: (key, params) => this.t(key, params), host: this },
      this.t("preview.discardEdits"),
      {
        confirmKey: "common.discard",
        danger: true
      }
    ).then((discard) => {
      discard && (this.dirty = false, retry?.());
    }), false) : true : (this.saveError = this.t("preview.finishEditLeave"), false);
  }
  commitPendingEdit() {
    return this.shadowRoot?.querySelector(
      "xlsx-editor"
    )?.commitEdit() ?? true;
  }
  async load() {
    this.saveAbort?.abort(), this.saveAbort = void 0, this.abort?.abort();
    let request = this.abort = new AbortController();
    this.retryable = false, this.editing = false, this.dirty = false, this.saving = false, this.saveError = "", this.saved = false, this.downloaded = false, this.status = "loading", this.text = "", this.frame = null, this.native = null;
    let detail = this.detail;
    if (!detail) return;
    let kind = detectContentKind(detail.attachment.name, detail.attachment.mime);
    try {
      let url = contentUrl(detail.url, this.ownerDocument.baseURI);
      if (!url) throw new Error(this.t("preview.noUrl"));
      let embed = this.embeds[detail.attachment.kind];
      if (embed || kind === "website") {
        if (this.frame = contentUrl(embed ? embed(detail) : url, this.ownerDocument.baseURI), !this.frame) throw new Error(this.t("preview.badEmbed"));
        this.status = "ready";
        return;
      }
      if (kind === "other") throw new Error(this.t("preview.noViewer"));
      this.retryable = !0;
      let bytes = await readContent(
        url,
        request.signal,
        kind === "markdown" || kind === "text" ? 2097152 : 33554432
      );
      if (request.signal.aborted) return;
      if (kind === "markdown" || kind === "text")
        this.text = new TextDecoder().decode(bytes);
      else {
        if (kind === "docx" && (await import('./docx.js')).registerDocxEditor(), kind === "xlsx" && (await import('./xlsx.js')).defineXlsxEditor(), kind === "vsdx" && (await import('./visio.js')).registerVisioViewer(), kind === "pptx" && (await import('./presentation-preview-HY6WTFEW.js')).defineTeamsPresentationPreview(), request.signal.aborted || (this.native = kind, await this.updateComplete, request.signal.aborted)) return;
        let viewer = this.shadowRoot?.querySelector("docx-editor, xlsx-editor, visio-viewer, teams-presentation-preview");
        if (!viewer) throw new Error(this.t("preview.notMounted"));
        await viewer.load(bytes, detail.attachment.name);
      }
      request.signal.aborted || (this.status = "ready");
    } catch (error) {
      if (request.signal.aborted) return;
      this.native = null, this.error = error instanceof Error ? localizeCoreText(error.message, this.i18n) : this.t("preview.failed"), this.status = "error";
    }
  }
  toggleWorkbook() {
    if (!this.commitPendingEdit()) {
      this.saveError = this.t("preview.finishEditSwitch");
      return;
    }
    this.saveError = "", this.editing = !this.editing;
  }
  async saveWorkbookCopy(download = false) {
    if (this.saving || !download && !this.saveCopy || this.native !== "xlsx" || !this.detail)
      return;
    if (!this.commitPendingEdit()) {
      this.saveError = this.t("preview.finishEditSave");
      return;
    }
    let viewer = this.shadowRoot?.querySelector("xlsx-editor");
    if (!viewer) return;
    let workbook = viewer.workbook, detail = this.detail, callback = this.saveCopy, request = this.abort, controller = new AbortController();
    this.saveAbort = controller;
    let stale = () => request?.signal.aborted || controller.signal.aborted || this.detail !== detail || viewer.workbook !== workbook;
    this.saving = true, this.saveError = "", this.saved = false, this.downloaded = false;
    try {
      let macros = viewer.requiresMacroCopy, signed = viewer.requiresSignatureCopy, plain = viewer.requiresSavePassword, pendingBytes = viewer.saveBytes("xlsx"), revision = this.revision, bytes = await pendingBytes;
      if (stale()) return;
      let extension = viewer.macroSaveExtension ?? saveExtension("", workbook ?? void 0), name = withExtension(detail.attachment.name, extension), warnings = [];
      if ((macros || viewer.requiresMacroCopy) && warnings.push(this.t("preview.macroCopy")), (signed || viewer.requiresSignatureCopy) && warnings.push(this.t("preview.signatureCopy")), (plain || viewer.requiresSavePassword) && warnings.push(this.t("preview.plainCopy")), warnings.length && (!await confirmTeams(
        { t: (key, params) => this.t(key, params), host: this },
        [...warnings, this.t(download ? "preview.confirmDownload" : "preview.confirmShare")].join(
          `

`
        ),
        { danger: !0 }
      ) || stale()))
        return;
      if (download) {
        downloadBytes(this.ownerDocument, bytes, name), this.downloaded = !0;
        return;
      }
      let blob = blobFor(bytes, name);
      if (await callback(new File([blob], name, { type: blob.type }), { signal: controller.signal }), stale()) return;
      !warnings.length && revision === this.revision && viewer.markClean(), this.saveError = "", this.saved = !0;
    } catch (error) {
      !request?.signal.aborted && !controller.signal.aborted && (this.saveError = error instanceof Error ? localizeCoreText(error.message, this.i18n) : this.t("preview.saveFailed"));
    } finally {
      this.saveAbort === controller && (this.saveAbort = void 0, request?.signal.aborted || (this.saving = false));
    }
  }
  cancelWorkbookSave() {
    this.saveAbort?.abort(), this.saveAbort = void 0, this.saving = false, this.saveError = this.t("preview.saveCanceled");
  }
  render() {
    let detail = this.detail;
    if (!detail) return nothing;
    let kind = detectContentKind(detail.attachment.name, detail.attachment.mime), url = contentUrl(detail.url, this.ownerDocument.baseURI);
    return html`<section aria-label=${this.t("preview.title")}>
			<header>
				<h2 tabindex="-1">${detail.attachment.name}</h2>
				${this.native === "xlsx" && this.status === "ready" ? workbookActions(
      { editing: this.editing, saving: this.saving, canShare: !!this.saveCopy },
      {
        toggle: () => this.toggleWorkbook(),
        share: () => {
          this.saveWorkbookCopy();
        },
        download: () => {
          this.saveWorkbookCopy(true);
        },
        cancel: () => this.cancelWorkbookSave()
      },
      this.i18n
    ) : nothing}
				${url ? html`<a href=${url} target="_blank" rel="noopener noreferrer">${this.t("preview.openExternally")}</a>` : nothing}
				<button
					type="button"
					@click=${() => this.dispatchEvent(new CustomEvent("teams-preview-close", { bubbles: true, composed: true }))}
				>
					${this.t("preview.close")}
				</button>
			</header>
			${this.native === "xlsx" ? html`<p class="hint">${this.t(this.saveCopy ? "preview.editsLocalShare" : "preview.editsLocal")}</p>` : nothing}
			${this.saved ? html`<p role="status">${this.t("preview.copyShared")}</p>` : nothing}
			${this.downloaded ? html`<p role="status">${this.t("preview.downloadStarted")}</p>` : nothing}
			${this.saveError ? html`<p role="alert">${this.saveError}</p>` : nothing}
			${this.status === "loading" ? html`<p role="status">${this.t("preview.loading")}</p>` : nothing}
			${this.status === "error" ? html`<p role="alert">${this.error}</p>
							${this.retryable ? html`<button type="button" @click=${() => {
      this.load();
    }}>${this.t("common.retry")}</button>` : nothing}` : nothing}
			${this.frame ? html`<p class="hint">${this.t("preview.blocksEmbedding")}</p>
							<iframe
								title=${detail.attachment.name}
								src=${this.frame}
								sandbox="allow-scripts allow-forms"
								referrerpolicy="no-referrer"
							></iframe>` : nothing}
			${keyed(
      detail,
      this.native === "docx" ? html`<docx-editor
							.readOnly=${ true}
							.locale=${this.i18n.locale}
							.fileName=${detail.attachment.name}
						></docx-editor>` : this.native === "xlsx" ? html`<xlsx-editor
								.readOnly=${!this.editing}
								.locale=${this.i18n.locale}
								.fileName=${detail.attachment.name}
								@workbook-change=${() => {
        this.revision++, this.saved = false, this.downloaded = false;
      }}
								@dirty-change=${(e) => this.dirty = e.detail.dirty}
								@readonly-change=${(e) => {
        this.editing = !e.detail.readOnly;
      }}
								@file-command=${(e) => {
        if (["save", "saveAs", "export", "exportCsv"].includes(e.detail.command) && !this.commitPendingEdit()) {
          e.preventDefault(), this.saveError = this.t("preview.finishEditSave");
          return;
        }
        e.detail.command === "save" && (e.preventDefault(), this.saveWorkbookCopy(!this.saveCopy)), (e.detail.command === "new" || e.detail.command === "open") && e.preventDefault();
      }}
							></xlsx-editor>` : this.native === "vsdx" ? html`<visio-viewer .showToolbar=${ false} locale=${this.i18n.locale}></visio-viewer>` : this.native === "pptx" ? html`<teams-presentation-preview></teams-presentation-preview>` : nothing
    )}
			${this.status === "ready" && !this.frame && !this.native ? html`<article>
							${kind === "markdown" ? markdownPreview(this.text, url, this.i18n) : html`<pre>${this.text}</pre>`}
						</article>` : nothing}
		</section>`;
  }
}, defineTeamsContentPreview = definer(
  "teams-content-preview",
  () => TeamsContentPreview
);

// raw-css:src/teams/app/channel-tab.css?raw
var channel_tab_default = ":host{flex:1;min-width:0;min-height:0;display:flex}";

// src/teams/app/channel-tab.ts
var TeamsChannelTab = class extends TeamsLitElement {
  static styles = unsafeCSS(withTokens(channel_tab_default));
  static properties = {
    tab: { attribute: false },
    client: { attribute: false },
    embeds: { attribute: false },
    canSave: { type: Boolean },
    detail: { state: true },
    error: { state: true },
    hostOpened: { state: true }
  };
  key = "";
  owner = null;
  generation = 0;
  constructor() {
    super(), this.tab = null, this.client = null, this.embeds = {}, this.canSave = false, this.detail = null, this.error = "", this.hostOpened = false;
  }
  updated(changed) {
    (changed.has("tab") || changed.has("client")) && this.resolve();
  }
  disconnectedCallback() {
    this.generation++, this.key = "", this.owner = null, super.disconnectedCallback();
  }
  connectedCallback() {
    super.connectedCallback(), this.hasUpdated && this.resolve();
  }
  async resolve() {
    let { tab, client } = this, key = tab ? `${tab.id}:${JSON.stringify(tab.content)}` : "";
    if (key === this.key && this.owner === client) return;
    this.key = key, this.owner = client;
    let generation = ++this.generation;
    if (this.detail = null, this.error = "", this.hostOpened = false, !tab || !client) return;
    let attachment = tab.content.type === "file" ? tab.content.attachment : { name: tab.name, kind: "other", mime: "text/html", url: tab.content.url };
    try {
      let url = tab.content.type === "file" ? await client.fileUrl(attachment) : attachment.url;
      if (generation !== this.generation || !this.isConnected) return;
      if (!url) throw new Error(this.t("tab.unresolved"));
      this.detail = { attachment, url, channelId: tab.channelId }, tab.content.type === "file" && this.openInHost();
    } catch (error) {
      generation === this.generation && (this.error = error instanceof Error ? localizeCoreText(error.message, this.i18n) : this.t("tab.openFailed"));
    }
  }
  saveCopy() {
    let { client, tab } = this;
    if (!(!this.canSave || !client || !tab))
      return async (file, options) => {
        await client.saveFileCopy(tab.channelId, file, options);
      };
  }
  openInHost() {
    this.hostOpened = !this.dispatchEvent(
      new CustomEvent("teams-open-file", {
        detail: this.detail,
        bubbles: true,
        composed: true,
        cancelable: true
      })
    );
  }
  render() {
    return this.hostOpened ? html`<p>${this.detail?.attachment.name}</p>
				<button type="button" @click=${() => this.openInHost()}>
					${this.t("tab.openDocument")}
				</button>` : html`${this.error ? html`<p role="alert">${this.error}</p>
						<button
							type="button"
							@click=${() => {
      this.key = "", this.resolve();
    }}
						>
							${this.t("common.retry")}
						</button>` : this.detail ? html`<teams-content-preview
							.detail=${this.detail}
							.embeds=${this.embeds}
							.saveCopy=${this.saveCopy()}
						></teams-content-preview>` : html`<p role="status">${this.t("tab.opening")}</p>`}`;
  }
}, defineTeamsChannelTab = definer("teams-channel-tab", () => TeamsChannelTab);

// raw-css:src/teams/app/files-panel.css?raw
var files_panel_default = ':host{min-width:0;min-height:0;font:var(--office-font-size) var(--office-font);color:var(--office-foreground);background:var(--office-background);flex-direction:column;flex:1;display:flex;overflow:auto}.toolbar,.transfer,form{align-items:center;gap:var(--office-space-3);padding:var(--office-space-3);flex-wrap:wrap;display:flex}input,button{font:inherit;color:inherit}input[type=search],input[name=name]{box-sizing:border-box;min-width:10em;padding:var(--office-space-2);background:var(--office-background);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md)}.toolbar input[type=search]{width:min(22em,100%)}.toolbar-space{flex:1}.file-picker{display:none}button{cursor:pointer;padding:var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background)}button:disabled{cursor:default;opacity:.5}button:hover:not(:disabled){background:var(--office-selected)}:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}.hint,[role=status],[role=alert]{padding:var(--office-space-2) var(--office-space-3);margin:0}.hint{color:var(--office-teams-text-subtle)}.file-list{min-width:0;min-height:0;padding:var(--office-space-3);flex:1;position:relative;overflow-x:auto}table{border-collapse:collapse;text-align:start;width:100%}th,td{padding:var(--office-space-3) var(--office-space-2);border-block-end:var(--office-border-width) solid var(--office-teams-divider)}th{text-align:start;font-weight:var(--office-font-weight-bold);white-space:nowrap}td:not(:first-child){color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm)}tbody tr:hover{background:var(--office-selected)}.none{padding-block:var(--office-space-6);text-align:center;color:var(--office-teams-text-subtle)}.file-name{align-items:center;gap:var(--office-space-3);min-width:12em;display:flex}.file-open{text-align:start;overflow-wrap:anywhere;background:0 0;border:0;min-width:0}.file-open:hover:not(:disabled){color:var(--office-teams-brand-ink);text-decoration:underline}.visually-hidden{clip-path:inset(50%);width:1em;height:1em;position:absolute;overflow:hidden}.badge{border-radius:var(--office-radius-md);background:var(--office-file-other);width:2.2em;height:2.2em;color:var(--office-call-foreground);font-weight:var(--office-font-weight-bold);flex-shrink:0;place-items:center;display:grid}.badge[data-kind=docx]{background:var(--office-file-docx)}.badge[data-kind=xlsx]{background:var(--office-file-xlsx)}.badge[data-kind=pptx]{background:var(--office-file-pptx)}.badge[data-kind=vsdx]{background:var(--office-file-vsdx)}.toolbar{z-index:2;background:var(--office-background);border-block-end:var(--office-border-width) solid var(--office-teams-divider);position:sticky;top:0}.new-command::part(button){padding:var(--office-space-2) var(--office-space-4);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);font-size:var(--office-font-size);border-radius:var(--office-radius-md);border-start-end-radius:0;border-end-end-radius:0}.new-command::part(caret){background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);border-start-start-radius:0;border-end-start-radius:0}.new-command::part(button):hover:not(:disabled),.new-command::part(caret):hover:not(:disabled){background:var(--office-teams-brand-hover)}.toolbar>button{align-items:center;gap:var(--office-space-2);min-height:var(--office-target-size);border-color:#0000;display:inline-flex}.icon{fill:none;stroke:currentColor;width:1.4em;height:1.4em;stroke-width:var(--office-icon-stroke);stroke-linecap:round;stroke-linejoin:round}.file-list{overscroll-behavior:contain;overflow:auto}th{z-index:1;background:var(--office-background);position:sticky;top:0}.sort-command{align-items:center;gap:var(--office-space-2);font-weight:inherit;white-space:nowrap;border:0;padding:0;display:flex}.sort-command span{color:var(--office-teams-text-subtle)}tbody tr:focus-within{background:var(--office-selected)}.badge{border-radius:var(--office-radius);clip-path:polygon(0 0,65% 0,100% 25%,100% 100%,0 100%);width:1.8em;height:2.3em;position:relative}.badge:before{content:"";inset-inline-end:0;background:color-mix(in srgb, currentColor 35%, transparent);width:35%;height:25%;position:absolute;top:0}@media (width<=48em){th:nth-child(3),td:nth-child(3),th:nth-child(4),td:nth-child(4){display:none}.file-name{gap:var(--office-space-2);min-width:0}td:nth-child(2){white-space:nowrap}}';

// raw-css:src/teams/app/file-actions.css?raw
var file_actions_default = ":host{font:inherit;color:inherit;display:block}button{font:inherit;color:inherit;cursor:pointer;border-radius:var(--office-radius);padding:var(--office-space-2) var(--office-space-3);background:0 0;border:0}button:hover{background:var(--office-selected)}button:disabled,button[aria-disabled=true]{opacity:.5;cursor:default}[popover]{min-width:15em;max-width:min(24em,90vw);padding:var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);box-shadow:var(--office-shadow-teams);color:var(--office-foreground);background:var(--office-popover);margin:auto}[popover] button{text-align:start;width:100%;display:block}p{margin:var(--office-space-2);font-size:var(--office-font-size-sm)}[role=alert]{color:var(--office-danger)}label{gap:var(--office-space-1);padding:var(--office-space-2);display:grid}input{box-sizing:border-box;width:100%;min-width:0;padding:var(--office-space-2);font:inherit;background:var(--office-field-background);color:inherit;border:var(--office-border-width) solid var(--office-field-border);border-radius:var(--office-radius)}:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}";

// src/teams/app/anchored-popover.ts
function toggleAnchoredPopover(panel, trigger) {
  if (panel.matches(":popover-open"))
    return panel.hidePopover(), false;
  panel.showPopover();
  let button = trigger.getBoundingClientRect(), bounds = panel.getBoundingClientRect(), view = panel.ownerDocument.defaultView;
  return panel.style.inset = "auto", panel.style.margin = "0", panel.style.left = `${Math.max(0, Math.min(button.right - bounds.width, view.innerWidth - bounds.width))}px`, panel.style.top = `${Math.max(0, Math.min(button.bottom, view.innerHeight - bounds.height))}px`, true;
}

// src/teams/app/file-actions.ts
var fileKey = (file) => JSON.stringify([file?.channelId, file?.messageId, file?.url, file?.name]), TeamsFileActions = class extends TeamsLitElement {
  static styles = unsafeCSS(withTokens(file_actions_default));
  static properties = {
    file: { attribute: false },
    client: { attribute: false },
    busy: { state: true },
    error: { state: true },
    copied: { state: true },
    copyUrl: { state: true },
    menuOpen: { state: true }
  };
  abort;
  toggleMenu() {
    let menu = this.renderRoot.querySelector("[popover]");
    toggleAnchoredPopover(menu, this.renderRoot.querySelector("button"));
  }
  constructor() {
    super(), this.file = null, this.client = null, this.busy = false, this.error = "", this.copied = false, this.copyUrl = "", this.menuOpen = false;
  }
  disconnectedCallback() {
    this.abort?.abort(), super.disconnectedCallback();
  }
  willUpdate(changed) {
    (changed.has("file") && fileKey(changed.get("file")) !== fileKey(this.file) || changed.has("client") && changed.get("client") !== void 0) && (this.abort?.abort(), this.copyUrl = "", this.error = "", this.copied = false, this.renderRoot.querySelector("[popover]")?.hidePopover());
  }
  open(action) {
    this.renderRoot.querySelector("[popover]")?.hidePopover(), this.dispatchEvent(
      new CustomEvent(`teams-files-${action}`, {
        detail: { attachment: this.file, ...action === "open" ? { mode: "teams" } : {} },
        bubbles: true,
        composed: true
      })
    );
  }
  async transfer(action, trigger) {
    if (this.busy || !this.file || !this.client) return;
    let { file, client } = this;
    if (!this.dispatchEvent(
      new CustomEvent("teams-file-transfer", {
        detail: { attachment: file, action },
        bubbles: true,
        composed: true,
        cancelable: true
      })
    ))
      return;
    let abort = new AbortController();
    this.abort = abort, this.busy = true, this.error = "", this.copied = false;
    try {
      let url = contentUrl(await client.fileUrl(file), this.ownerDocument.baseURI);
      if (!this.isConnected || abort.signal.aborted) return;
      if (!url) throw new Error(this.t("core.fileGone"));
      if (action === "download") {
        let bytes = await readContent(url, abort.signal, 33554432);
        this.isConnected && !abort.signal.aborted && downloadBytes(
          this.ownerDocument,
          bytes,
          file.name,
          file.mime ?? "application/octet-stream"
        );
      } else {
        this.copyUrl = url;
        try {
          await navigator.clipboard.writeText(url), !abort.signal.aborted && this.isConnected && (this.copied = !0);
        } catch {
        }
      }
    } catch (error) {
      abort.signal.aborted || (this.error = error instanceof Error ? localizeCoreText(error.message, this.i18n) : this.t("files.accessFailed"));
    } finally {
      this.abort === abort && (this.abort = void 0, this.renderRoot.querySelector(".cancel-transfer:focus") && trigger.focus(), this.busy = false);
    }
  }
  render() {
    return html`<button
				type="button"
				aria-label=${this.t("files.moreActions", { name: this.file?.name ?? this.t("files.fileFallback") })}
				?disabled=${!this.file?.url}
				aria-controls="actions"
				aria-expanded=${String(this.menuOpen)}
				@click=${this.toggleMenu}
			>
				…
			</button>
			<div
				id="actions"
				popover="auto"
				aria-label=${this.t("files.actions")}
				@toggle=${() => this.menuOpen = this.renderRoot.querySelector("[popover]").matches(":popover-open")}
			>
				<button type="button" @click=${() => this.open("open")}>
					${this.t("files.openInTeams")}
				</button>
				<button type="button" @click=${() => this.open("browser")}>
					${this.t("files.openInBrowser")}
				</button>
				<button
					type="button"
					aria-disabled=${String(this.busy)}
					@click=${(event) => {
      this.transfer("download", event.currentTarget);
    }}
				>
					${this.t("files.download")}
				</button>
				<button
					type="button"
					aria-disabled=${String(this.busy)}
					@click=${(event) => {
      this.transfer("copy", event.currentTarget);
    }}
				>
					${this.t("files.copyLink")}
				</button>
				<button type="button" @click=${() => this.open("pin")}>${this.t("files.pinAsTab")}</button>
				${this.busy ? html`<p role="status">${this.t("files.preparingFile")}</p>
								<button type="button" class="cancel-transfer" @click=${() => this.abort?.abort()}>
									${this.t("common.cancel")}
								</button>` : nothing}
				${this.error ? html`<p role="alert">${this.error}</p>` : nothing}
				${this.copied ? html`<p role="status">${this.t("files.linkCopied")}</p>` : nothing}
				${this.copyUrl ? html`<label>${this.t("files.fileLink")}<input readonly .value=${this.copyUrl} @focus=${(event) => event.target.select()} /></label>` : nothing}
			</div>`;
  }
}, defineTeamsFileActions = definer("teams-file-actions", () => TeamsFileActions);

// src/teams/app/files-panel.ts
var TeamsFilesPanel = class extends TeamsLitElement {
  static styles = unsafeCSS(withTokens(files_panel_default));
  static properties = {
    client: { attribute: false },
    files: { attribute: false },
    channelId: { attribute: false },
    channelName: { attribute: false },
    canUpload: { type: Boolean },
    query: { state: true },
    creating: { state: true },
    sortField: { state: true },
    sortDirection: { state: true },
    busy: { state: true },
    error: { state: true },
    destination: { state: true },
    transfer: { state: true },
    canceled: { state: true }
  };
  active;
  retry;
  constructor() {
    super(), this.client = null, this.files = [], this.channelId = "", this.channelName = "", this.canUpload = false, this.query = "", this.creating = false, this.sortField = "ts", this.sortDirection = "descending", this.busy = false, this.error = "", this.destination = "", this.transfer = null, this.canceled = false;
  }
  disconnectedCallback() {
    this.active?.abort(), super.disconnectedCallback();
  }
  connectedCallback() {
    defineTeamsFileActions(), defineMenuButton(), defineMenuItem(), super.connectedCallback();
  }
  updated(changed) {
    changed.has("client") && (this.active?.abort(), this.active = void 0, this.busy = false, this.transfer = null, this.canceled = false, this.retry = void 0, this.error = "");
  }
  emit(action, attachment) {
    this.dispatchEvent(
      new CustomEvent(`teams-files-${action}`, {
        detail: { attachment },
        bubbles: true,
        composed: true
      })
    );
  }
  async run(task) {
    if (this.busy) return;
    let client = this.client, controller = new AbortController();
    this.active = controller, this.retry !== task && (this.destination = this.channelName), this.busy = true, this.error = "", this.canceled = false, this.transfer = null, this.retry = task;
    try {
      await task({
        signal: controller.signal,
        onProgress: (progress) => {
          this.active === controller && this.client === client && this.isConnected && (this.transfer = progress);
        }
      }), this.client === client && this.active === controller && (this.retry = void 0);
    } catch (error) {
      this.client === client && this.active === controller && this.isConnected && (this.canceled = controller.signal.aborted, this.canceled || (this.error = error instanceof Error ? localizeCoreText(error.message, this.i18n) : this.t("files.shareFailed")));
    } finally {
      this.active === controller && (this.active = void 0, this.busy = false);
    }
  }
  upload(event) {
    let input = event.target, files = Array.from(input.files ?? []);
    input.value = "";
    let { client, channelId } = this;
    !client || !files.length || this.run(client.prepareFileUpload(channelId, files));
  }
  create(event) {
    event.preventDefault();
    let name = String(new FormData(event.target).get("name") ?? ""), { client, channelId } = this;
    client && this.run(async (options) => {
      let attachment = await client.createWorkbook(channelId, name, options);
      !this.isConnected || this.client !== client || this.channelId !== channelId || (this.creating = false, this.emit("open", { ...attachment, channelId }));
    });
  }
  closeWorkbookForm() {
    this.renderRoot.querySelector(".new-command")?.focus(), this.creating = false;
  }
  sortHeading(field, label) {
    let active = this.sortField === field;
    return html`<th scope="col" aria-sort=${active ? this.sortDirection : nothing}>
			<button
				type="button"
				class="sort-command"
				@click=${() => {
      this.sortDirection = active && this.sortDirection === "ascending" ? "descending" : "ascending", this.sortField = field;
    }}
			>
				${label}<span aria-hidden="true"
					>${active ? this.sortDirection === "ascending" ? "\u2191" : "\u2193" : "\u2195"}</span
				>
			</button>
		</th>`;
  }
  get displayedFiles() {
    return sortFiles(filterFiles(this.files, this.query), this.sortField, this.sortDirection);
  }
  /** After a preview, restore the original row or the search control if the file disappeared. */
  async focusFile(messageId, name, url) {
    if (await this.updateComplete, !this.isConnected) return;
    let index = this.displayedFiles.findIndex(
      (file) => file.messageId === messageId && file.name === name && file.url === url
    ), button = this.renderRoot.querySelectorAll(".file-open")[index];
    button && !button.disabled ? button.focus() : this.renderRoot.querySelector('input[type="search"]')?.focus();
  }
  render() {
    let files = this.displayedFiles, noMatch = files.length === 0 && this.query.trim() ? this.t("files.noMatch") : void 0, disabled = this.busy || !this.canUpload || !this.channelId;
    return html`<div class="toolbar" role="toolbar" aria-label=${this.t("files.actions")}>
				<office-ui-menu-button
					class="new-command"
					label=${this.t("files.new")}
					.disabled=${disabled}
					@office-command=${async (event) => {
      event.detail.command !== "new-workbook" || disabled || (this.creating = true, await this.updateComplete, this.renderRoot.querySelector('input[name="name"]')?.focus());
    }}
				>
					<office-ui-menu-item
						label=${this.t("files.newWorkbook")}
						command="new-workbook"
					></office-ui-menu-item>
				</office-ui-menu-button>
				<button
					type="button"
					?disabled=${disabled}
					@click=${() => this.renderRoot.querySelector('input[type="file"]')?.click()}
				>
					${icon("upload")} ${this.t("files.upload")}
				</button>
				<input
					type="file"
					class="file-picker"
					aria-label=${this.t("files.uploadFiles")}
					multiple
					?disabled=${disabled}
					@change=${this.upload}
				/>
				<span class="toolbar-space"></span>
				<input
					type="search"
					aria-label=${this.t("files.search")}
					placeholder=${this.t("files.search")}
					.value=${this.query}
					@input=${(e) => this.query = e.target.value}
				/>
			</div>
			<span aria-live="polite" aria-atomic="true" class="visually-hidden"
				>${noMatch ?? nothing}</span
			>
			<p class="hint">
				${this.canUpload ? this.t("files.sharedIn", { channel: this.channelName }) : this.t("files.configureStorage")}
			</p>
			${this.creating ? html`<form
							aria-label=${this.t("files.createWorkbook")}
							@submit=${this.create}
							@keydown=${(event) => {
      event.key !== "Escape" || event.isComposing || event.defaultPrevented || this.busy || (event.preventDefault(), event.stopPropagation(), this.closeWorkbookForm());
    }}
						>
							<input
								name="name"
								aria-label=${this.t("files.workbookName")}
								placeholder=${this.t("files.workbookName")}
								maxlength="75"
								required
								?disabled=${this.busy}
							/>
							<button type="submit" ?disabled=${disabled}>
								${this.t("files.createWorkbookButton")}
							</button>
							<button type="button" ?disabled=${this.busy} @click=${this.closeWorkbookForm}>
								${this.t("common.cancel")}
							</button>
						</form>` : nothing}
			${this.busy ? html`<div class="transfer">
							<p role="status">
								${this.t("files.sharing", {
      channel: this.destination,
      phase: this.t(
        this.transfer?.phase === "preparing" ? "files.preparing" : "files.uploading"
      ),
      file: this.transfer?.fileName ?? "",
      completed: this.transfer?.completed ?? 0,
      total: this.transfer?.total ?? 0
    })}
							</p>
							${this.transfer ? html`<progress aria-label=${this.t("files.uploaded")} max=${this.transfer.total} value=${this.transfer.completed}></progress>` : nothing}
							<button type="button" @click=${() => this.active?.abort()}>
								${this.t("files.cancelSharing")}
							</button>
						</div>` : nothing}
			${this.error || this.canceled ? html`${this.canceled ? html`<p role="status">${this.t("files.canceled", { channel: this.destination })}</p>` : html`<p role="alert">${this.t("files.failed", { channel: this.destination, error: this.error })}</p>`}
							<button
								type="button"
								?disabled=${this.busy}
								@click=${() => this.retry && void this.run(this.retry)}
							>
								${this.t("files.retry")}
							</button>` : nothing}
			<div class="file-list">
				<table aria-label=${this.t("files.shared")}>
					<thead>
						<tr>
							${this.sortHeading("name", this.t("files.name"))}
							${this.sortHeading("ts", this.t("files.sharedOn"))}
							${this.sortHeading("author", this.t("files.sharedBy"))}
							<th scope="col">${this.t("files.location")}</th>
							<th scope="col">
								<span class="visually-hidden">${this.t("files.actionsColumn")}</span>
							</th>
						</tr>
					</thead>
					<tbody>
						${files.length ? files.map(
      (file) => html`<tr>
												<td>
													<div class="file-name">
														<span class="badge" data-kind=${file.kind}
															>${{ docx: "W", xlsx: "X", pptx: "P", vsdx: "V", other: "F" }[file.kind]}</span
														>
														<button
															class="file-open"
															type="button"
															aria-label=${this.t("chat.openFile", { name: file.name })}
															title=${file.name}
															?disabled=${!file.url}
															@click=${() => this.emit("open", file)}
														>
															${file.name}
														</button>
													</div>
												</td>
												<td>
													<time>${new Date(file.ts).toLocaleDateString(this.i18n.intl)}</time>
												</td>
												<td>${file.author}</td>
												<td># ${file.channelName || this.channelName}</td>
												<td>
													<teams-file-actions
														.file=${file}
														.client=${this.client}
													></teams-file-actions>
												</td>
											</tr>`
    ) : html`<tr>
										<td colspan="5" class="none">${noMatch ?? this.t("files.none")}</td>
									</tr>`}
					</tbody>
				</table>
			</div>`;
  }
}, defineTeamsFilesPanel = definer("teams-files-panel", () => TeamsFilesPanel);

// raw-css:src/teams/app/teams-settings.css?raw
var teams_settings_default = ":host{font:var(--office-font-size) var(--office-font);color:var(--office-foreground)}dialog{box-sizing:border-box;border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-lg);background:var(--office-popover);width:min(76em,94vw);max-height:90dvh;color:inherit;box-shadow:var(--office-shadow-teams);padding:0;overflow:hidden}dialog::backdrop{background:var(--office-overlay)}:host([embedded]){height:100%;min-height:0;display:block}:host([embedded]:not([open])){display:none}:host([embedded]) dialog{width:100%;max-width:none;height:100%;max-height:none;box-shadow:none;border:0;border-radius:0;margin:0;position:relative}:host([embedded]) dialog[open]{flex-direction:column;display:flex}:host([embedded]) .settings-layout{flex:1;height:auto}form{gap:var(--office-space-3);padding:var(--office-space-5);display:grid}header{padding:var(--office-space-4) var(--office-space-5);border-block-end:var(--office-border-width) solid var(--office-teams-divider);justify-content:space-between;align-items:center;gap:var(--office-space-3);display:flex}header input{width:min(24em,50%);min-width:0;margin-inline-start:auto}.settings-results ul{gap:var(--office-space-3);padding:0;list-style:none;display:grid}.settings-results button{gap:var(--office-space-2);text-align:start;width:100%;display:grid}.settings-results button:hover{background:var(--office-selected)}h1{font-size:var(--office-font-size-lg);margin:0}.settings-layout{grid-template-columns:19em minmax(0,1fr);height:min(42em,90dvh - 5em);min-height:0;display:grid}nav{gap:var(--office-space-1);min-height:0;padding:var(--office-space-3);background:var(--office-teams-panel);border-inline-end:var(--office-border-width) solid var(--office-teams-divider);flex-direction:column;display:flex;overflow-y:auto}nav button{align-items:center;gap:var(--office-space-3);text-align:start;background:0 0;border:0;min-height:3em;display:flex}nav button:hover{background:var(--office-selected)}.icon{fill:none;stroke:currentColor;stroke-width:1.5px;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;width:1.4em;height:1.4em}nav button[aria-selected=true]{background:var(--office-teams-brand-subtle);color:var(--office-teams-brand-ink);font-weight:var(--office-font-weight-bold)}.settings-content{overscroll-behavior:contain;min-width:0;min-height:0;overflow:auto}section{padding:var(--office-space-5)}section h3{margin:var(--office-space-5) 0 var(--office-space-3);font-size:var(--office-font-size)}section h2+h3{margin-top:var(--office-space-4)}[hidden]{display:none!important}.description{color:var(--office-teams-text-subtle);line-height:1.5}office-ui-switch{--office-switch-track-on:var(--office-teams-brand)}.preference{padding-block:var(--office-space-3);border-block-end:var(--office-border-width) solid var(--office-teams-divider);justify-content:space-between;align-items:center;font-weight:400;display:flex}h2{z-index:1;margin:calc(-1 * var(--office-space-5)) calc(-1 * var(--office-space-5)) var(--office-space-4);padding:var(--office-space-5);background:var(--office-popover);border-bottom:var(--office-border-width) solid var(--office-teams-divider);font-size:var(--office-font-size-lg);position:sticky;top:0}label{gap:var(--office-space-1);font-weight:var(--office-font-weight-bold);display:grid}small{color:var(--office-teams-text-subtle);font-weight:400}input,textarea,select{padding:var(--office-space-2);border:var(--office-border-width) solid var(--office-field-border);border-radius:var(--office-radius);background:var(--office-field-background);color:inherit;font:inherit}textarea{min-height:5.5em;font-family:ui-monospace,monospace;font-size:.9em}.issues{color:var(--office-danger);font-size:var(--office-font-size-sm);margin:0;padding-inline-start:1.2em}.actions{justify-content:flex-end;gap:var(--office-space-2);display:flex}button{padding:var(--office-space-2) var(--office-space-4);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);color:inherit;font:inherit;cursor:pointer}button.primary{background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);border-color:#0000}button.primary:hover{background:var(--office-teams-brand-hover)}:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}@media (width<=48em){.settings-layout{grid-template-rows:auto minmax(0,1fr);grid-template-columns:minmax(0,1fr);min-height:0}nav{border-inline-end:0;border-block-end:var(--office-border-width) solid var(--office-teams-divider);max-height:30dvh}}.notification-level{gap:var(--office-space-2);margin:var(--office-space-3) 0 0;border:0;padding:0;display:grid}.notification-level legend{margin-bottom:var(--office-space-2);font-weight:var(--office-font-weight-bold);padding:0}.notification-choice{align-items:flex-start;gap:var(--office-space-3);padding:var(--office-space-2) var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);cursor:pointer;font-weight:400;display:flex}.notification-choice:has(input:checked){border-color:var(--office-teams-brand);background:var(--office-teams-brand-subtle)}.notification-choice input{accent-color:var(--office-teams-brand);margin-block-start:var(--office-space-1)}.notification-choice span{gap:var(--office-space-1);display:grid}.notification-choice small{color:var(--office-teams-text-subtle)}@media (forced-colors:active){nav button[aria-selected=true],.notification-choice:has(input:checked){forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}}";

// raw-css:src/teams/app/settings-previews.css?raw
var settings_previews_default = ".theme-options,.density-options{gap:var(--office-space-3);flex-wrap:wrap;display:flex}.theme-options button{gap:var(--office-space-3);padding:var(--office-space-2);text-align:start;min-width:9em;display:grid}.theme-options button[aria-pressed=true],.density-choice:has(input:checked){border-color:var(--office-teams-brand);box-shadow:inset 0 0 0 var(--office-border-width) var(--office-teams-brand)}.theme-swatch{--preview-paper:var(--office-call-foreground);--preview-ink:var(--office-call-background);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius);background:var(--preview-paper);grid-template-rows:.7em 1fr;grid-template-columns:.7em 2.4em 1fr;width:9em;height:5.5em;display:grid;overflow:hidden}.theme-swatch[data-theme=dark]{--preview-paper:var(--office-call-background);--preview-ink:var(--office-call-foreground)}.theme-swatch[data-theme=system]{background:linear-gradient(90deg, var(--office-call-foreground) 50%, var(--office-call-background) 50%)}.preview-toolbar{background:var(--office-teams-brand);grid-column:1/-1}.preview-rail,.preview-sidebar{background:color-mix(in srgb, var(--preview-ink) 8%, var(--preview-paper));border-inline-end:var(--office-border-width) solid var(--office-teams-divider)}.preview-sidebar,.preview-conversation{gap:var(--office-space-2);padding:var(--office-space-2);flex-direction:column;display:flex}.preview-sidebar i,.preview-conversation i{border-radius:var(--office-radius);background:color-mix(in srgb, var(--preview-ink) 25%, var(--preview-paper));height:.4em}.preview-conversation i{width:80%;height:.8em}.preview-conversation i:nth-child(2){background:var(--office-teams-brand-subtle);align-self:flex-end}.density-options{margin:var(--office-space-5) 0 0;padding:var(--office-space-5) 0 0;border:0;border-top:var(--office-border-width) solid var(--office-teams-divider)}.density-options legend{float:inline-start;width:100%;font-weight:var(--office-font-weight-bold);margin-bottom:var(--office-space-3)}.density-choice{gap:var(--office-space-3);width:13em;padding:var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);cursor:pointer;flex-direction:column;font-weight:400;display:flex;position:relative}.density-choice input{accent-color:var(--office-teams-brand);position:absolute;inset-block-end:var(--office-space-2);inset-inline-end:var(--office-space-2)}.density-caption{gap:var(--office-space-1);padding-inline-end:var(--office-space-5);display:grid}.density-preview{justify-content:center;gap:var(--office-space-3);height:7em;padding:var(--office-space-3);border-radius:var(--office-radius);background:var(--office-teams-panel);flex-direction:column;display:flex}.preview-message{gap:var(--office-space-2);align-items:flex-start;display:flex}.preview-message>i{background:var(--office-teams-brand-subtle);border:var(--office-border-width) solid var(--office-teams-brand);border-radius:50%;width:1.1em;height:1.1em}.preview-message>span{gap:var(--office-space-1);flex:1;display:grid}.preview-message b{background:var(--office-teams-text-subtle);border-radius:var(--office-radius);width:75%;height:.3em}.preview-message b+b{opacity:.4;width:100%}.density-preview[data-density=compact]{gap:var(--office-space-1)}.density-preview[data-density=compact] .preview-message>i{width:.7em;height:.7em}.density-preview[data-density=compact] .preview-message>span{align-items:center;display:flex}@media (forced-colors:active){.theme-options button[aria-pressed=true],.density-choice:has(input:checked){outline:var(--office-focus-width) solid Highlight}}";
var THEME_KEY = {
  system: "settings.themeSystem",
  light: "settings.themeLight",
  dark: "settings.themeDark"
};
function themeChoices(current, change, i18n = teamsI18n()) {
  return html`<div class="theme-options" role="group" aria-label=${i18n.t("settings.theme")}>
		${["system", "light", "dark"].map(
    (theme) => html`<button
					type="button"
					aria-pressed=${String(current === theme)}
					@click=${() => change(theme)}
				>
					<span class="theme-swatch" data-theme=${theme} aria-hidden="true">
						<span class="preview-toolbar"></span>
						<span class="preview-rail"></span>
						<span class="preview-sidebar"><i></i><i></i><i></i></span>
						<span class="preview-conversation"><i></i><i></i><i></i></span>
					</span>
					<span>${i18n.t(THEME_KEY[theme])}</span>
				</button>`
  )}
	</div>`;
}

// src/teams/app/settings-connection.ts
function parseIceLines(text) {
  return text.split(`
`).map((line) => line.trim()).filter(Boolean).map((line) => {
    let [urls = "", username, credential] = line.split(/\s+/u);
    return {
      urls: urls.split(",").filter(Boolean),
      ...username ? { username } : {},
      ...credential ? { credential } : {}
    };
  });
}
var iceToText = (config) => config.iceServers.map(
  (server) => [[server.urls].flat().join(","), server.username, server.credential].filter(Boolean).join(" ")
).join(`
`);
function densityChoices(density, change, i18n = teamsI18n()) {
  let { t } = i18n;
  return html`<fieldset class="density-options">
		<legend>${t("settings.density")}</legend>
		${["comfy", "compact"].map(
    (value) => html`<label class="density-choice">
					<input
						type="radio"
						name="chat-density"
						value=${value}
						.checked=${density === value}
						@change=${() => change(value)}
					/>
					<span class="density-preview" data-density=${value} aria-hidden="true">
						${[0, 1, 2].map(
      () => html`<span class="preview-message"
									><i></i><span><b></b><b></b></span
								></span>`
    )}
					</span>
					<span class="density-caption"
						><strong>${t(value === "comfy" ? "settings.comfy" : "settings.compact")}</strong>
						<small
							>${t(value === "comfy" ? "settings.comfyText" : "settings.compactText")}</small
						></span
					>
				</label>`
  )}
	</fieldset>`;
}
var LEVELS = [
  ["all", "settings.levelAll", "settings.levelAllText"],
  ["mentions", "settings.levelMentions", "settings.levelMentionsText"],
  ["off", "settings.levelOff", "settings.levelOffText"]
], PERMISSION_KEY = {
  granted: "settings.permissionGranted",
  default: "settings.permissionDefault",
  denied: "settings.permissionDenied",
  unsupported: "settings.permissionUnsupported"
}, desktopPermission = () => globalThis.Notification?.permission ?? "unsupported";
function notificationChoices(settings, permission, handlers, i18n = teamsI18n()) {
  let { t } = i18n;
  return html`<fieldset class="notification-level">
			<legend>${t("settings.notifyAbout")}</legend>
			${LEVELS.map(
    ([level, label, description]) => html`<label class="notification-choice">
						<input
							type="radio"
							name="notification-level"
							value=${level}
							.checked=${settings.level === level}
							@change=${() => handlers.change({ level })}
						/>
						<span><strong>${t(label)}</strong><small>${t(description)}</small></span>
					</label>`
  )}
		</fieldset>
		<h3>${t("settings.sound")}</h3>
		<label class="preference"
			><span>${t("settings.soundText")}</span
			><office-ui-switch
				aria-label=${t("settings.soundLabel")}
				.checked=${settings.sound}
				@change=${(event) => handlers.change({ sound: event.target.checked })}
			></office-ui-switch
		></label>
		<h3>${t("settings.desktop")}</h3>
		<p class="description" role="status">${t(PERMISSION_KEY[permission])}</p>
		${permission === "default" ? html`<button type="button" class="primary" @click=${handlers.requestPermission}>
						${t("settings.enableDesktop")}
					</button>` : ""}
		<p class="description">${t("settings.dndNote")}</p>`;
}
var SETTINGS_CATEGORIES = [
  ["general", "settings.general"],
  ["appearance", "settings.appearance"],
  ["notifications", "settings.notifications"],
  ["files", "settings.files"],
  ["connection", "settings.connection"]
], TOPICS = [
  { category: "general", title: "settings.profile", description: "settings.topic.profile" },
  { category: "appearance", title: "settings.theme", description: "settings.topic.theme" },
  { category: "appearance", title: "settings.density", description: "settings.topic.density" },
  { category: "appearance", title: "settings.appNames", description: "settings.appNamesText" },
  {
    category: "notifications",
    title: "settings.activityNotifications",
    description: "settings.topic.activityNotifications"
  },
  { category: "notifications", title: "settings.sound", description: "settings.soundText" },
  {
    category: "notifications",
    title: "settings.desktop",
    description: "settings.topic.desktop"
  },
  {
    category: "notifications",
    title: "settings.followed",
    description: "settings.topic.followed"
  },
  { category: "files", title: "settings.fileOpen", description: "settings.topic.fileOpen" },
  {
    category: "connection",
    title: "settings.connection",
    description: "settings.topic.connection"
  }
], categoryLabel = (category, i18n) => i18n.t(SETTINGS_CATEGORIES.find(([id]) => id === category)[1]);
function searchKey(text, locale) {
  return text.toLocaleLowerCase(locale).normalize("NFD").replace(/(\p{Script=Latin})\p{M}+/gu, "$1").normalize("NFC");
}
function settingsSearch(query, select, i18n = teamsI18n()) {
  let { t } = i18n, words = searchKey(query.trim(), i18n.locale).split(/\s+/u), topics = TOPICS.map((topic) => ({
    category: topic.category,
    title: t(topic.title),
    description: t(topic.description)
  })), titleMatches = [], otherMatches = [];
  for (let topic of topics) {
    let title = searchKey(topic.title, i18n.locale);
    if (words.every((word) => title.includes(word))) {
      titleMatches.push(topic);
      continue;
    }
    let text = searchKey(
      `${categoryLabel(topic.category, i18n)} ${topic.title} ${topic.description}`,
      i18n.locale
    );
    words.every((word) => text.includes(word)) && otherMatches.push(topic);
  }
  let matches = [...titleMatches, ...otherMatches];
  return html`<section class="settings-results" aria-label=${t("settings.resultsLabel")}>
		<h2>${t("settings.results")}</h2>
		<p role="status">
			${matches.length ? i18n.tn("settings.found", matches.length) : t("settings.noMatch")}
		</p>
		<ul>
			${matches.map(
    (topic) => html`<li>
						<button type="button" @click=${() => select(topic)}>
							<strong>${topic.title}</strong><span>${categoryLabel(topic.category, i18n)}</span
							><small>${topic.description}</small>
						</button>
					</li>`
  )}
		</ul>
	</section>`;
}

// src/teams/app/teams-settings.ts
var TeamsSettings = class extends TeamsLitElement {
  static styles = [unsafeCSS(withTokens(teams_settings_default)), unsafeCSS(withTokens(settings_previews_default))];
  static properties = {
    config: { attribute: false },
    open: { type: Boolean, reflect: true },
    embedded: { type: Boolean, reflect: true },
    issues: { state: true },
    category: { state: true },
    theme: { attribute: false },
    followSettings: { attribute: false },
    notificationSettings: { attribute: false },
    userName: { attribute: false },
    fileOpenPreference: { attribute: false },
    chatDensity: { attribute: false },
    showAppNames: { attribute: false },
    query: { state: true }
  };
  constructor() {
    super(), this.config = { mode: "local", iceServers: [] }, this.open = false, this.embedded = false, this.issues = [], this.category = "general", this.theme = "system", this.followSettings = { started: true, replied: true }, this.notificationSettings = { level: "all", sound: true }, this.userName = "", this.fileOpenPreference = "teams", this.chatDensity = "comfy", this.showAppNames = true, this.query = "";
  }
  willUpdate(changed) {
    changed.has("open") && this.open && (this.query = "");
  }
  updated(changed) {
    if (changed.has("category")) {
      let content = this.renderRoot.querySelector(".settings-content");
      content && (content.scrollTop = 0);
    }
    let dialog = this.renderRoot.querySelector("dialog");
    if (dialog) {
      if (changed.has("open") && this.open) {
        let c = this.config;
        for (let [id, value] of Object.entries({
          mode: c.mode,
          sync: c.syncUrl ?? "",
          signal: c.signalingUrl ?? "",
          token: c.token ?? "",
          ice: iceToText(c),
          policy: c.iceTransportPolicy ?? "all"
        }))
          this.field(id).value = value;
      }
      this.open && !dialog.open && (this.embedded ? dialog.show() : dialog.showModal(), this.renderRoot.querySelector('input[type="search"]')?.focus()), !this.open && dialog.open && dialog.close();
    }
  }
  field(id) {
    return this.renderRoot.querySelector(`#${id}`);
  }
  apply(event) {
    event.preventDefault();
    let { config, issues } = parseServerConfig({
      mode: this.field("mode").value,
      syncUrl: this.field("sync").value,
      signalingUrl: this.field("signal").value,
      token: this.field("token").value,
      iceServers: parseIceLines(this.field("ice").value),
      iceTransportPolicy: this.field("policy").value
    });
    this.issues = issues, !(this.field("mode").value === "server" && config.mode === "local") && this.dispatchEvent(
      new CustomEvent("teams-settings-apply", {
        detail: { config },
        bubbles: true,
        composed: true
      })
    );
  }
  close() {
    this.issues = [], this.dispatchEvent(new CustomEvent("teams-settings-close", { bubbles: true, composed: true }));
  }
  render() {
    let c = this.config;
    return html`
			<dialog
				aria-label=${this.t("settings.title")}
				@close=${() => {
      this.open && this.close();
    }}
				@cancel=${(event) => {
      event.preventDefault(), this.close();
    }}
				@keydown=${(event) => {
      this.embedded && event.key === "Escape" && !event.defaultPrevented && !event.isComposing && (event.preventDefault(), this.close());
    }}
			>
				<header>
					<h1>${this.t("settings.title")}</h1>
					<input
						type="search"
						aria-label=${this.t("settings.search")}
						placeholder=${this.t("settings.search")}
						.value=${this.query}
						@input=${(event) => this.query = event.target.value}
						@keydown=${(event) => {
      event.key !== "Escape" || event.isComposing || event.defaultPrevented || !this.query || (event.preventDefault(), this.query = "");
    }}
					/>
					<button
						type="button"
						class="close"
						aria-label=${this.t("settings.close")}
						@click=${this.close}
					>
						×
					</button>
				</header>
				<div class="settings-layout">
					<nav
						aria-label=${this.t("settings.categories")}
						role="tablist"
						aria-orientation="vertical"
						@keydown=${(event) => {
      let index = SETTINGS_CATEGORIES.findIndex(([id]) => id === this.category), next = event.key === "ArrowDown" ? (index + 1) % SETTINGS_CATEGORIES.length : event.key === "ArrowUp" ? (index + SETTINGS_CATEGORIES.length - 1) % SETTINGS_CATEGORIES.length : event.key === "Home" ? 0 : event.key === "End" ? SETTINGS_CATEGORIES.length - 1 : -1;
      next < 0 || (event.preventDefault(), this.category = SETTINGS_CATEGORIES[next][0], this.query = "", this.renderRoot.querySelector(`#settings-${this.category}`)?.focus());
    }}
					>
						${SETTINGS_CATEGORIES.map(
      ([id, label]) => html`<button
									id=${`settings-${id}`}
									role="tab"
									type="button"
									aria-selected=${String(!this.query.trim() && this.category === id)}
									tabindex=${this.category === id ? 0 : -1}
									aria-controls=${`panel-${id}`}
									@click=${() => {
        this.category = id, this.query = "";
      }}
								>
									${icon({ general: "settings", appearance: "formatPainter", notifications: "message", files: "folder", connection: "screenShare" }[id])}<span
										>${this.t(label)}</span
									>
								</button>`
    )}
					</nav>
					<div class="settings-content">
						${this.query.trim() ? settingsSearch(
      this.query,
      async (topic) => {
        if (this.category = topic.category, this.query = "", await this.updateComplete, !this.open || this.query.trim() || this.category !== topic.category)
          return;
        let panel = this.renderRoot.querySelector(
          `#panel-${topic.category}`
        ), heading = [...panel.querySelectorAll("h2, h3, legend")].find(
          (element) => element.textContent?.trim() === topic.title
        ) ?? panel;
        heading.tabIndex = -1, heading.focus();
      },
      this.i18n
    ) : nothing}
						<section
							id="panel-general"
							role="tabpanel"
							aria-labelledby="settings-general"
							?hidden=${!!this.query.trim() || this.category !== "general"}
						>
							<h2>${this.t("settings.general")}</h2>
							<h3>${this.t("settings.profile")}</h3>
							<p>${this.userName || this.t("settings.defaultUser")}</p>
							<h3>${this.t("settings.workspace")}</h3>
							<p>
								${this.t(c.mode === "local" ? "profile.localWorkspace" : "settings.connectedWorkspace")}
							</p>
							<p class="description">${this.t("settings.savedNote")}</p>
						</section>
						<section
							id="panel-appearance"
							role="tabpanel"
							aria-labelledby="settings-appearance"
							?hidden=${!!this.query.trim() || this.category !== "appearance"}
						>
							<h2>${this.t("settings.appearance")}</h2>
							<h3>${this.t("settings.theme")}</h3>
							${themeChoices(this.theme, (theme) => this.dispatchEvent(new CustomEvent("teams-settings-theme", { detail: { theme }, bubbles: true, composed: true })), this.i18n)}
							${densityChoices(this.chatDensity, (density) => this.dispatchEvent(new CustomEvent("teams-settings-density", { detail: { density }, bubbles: true, composed: true })), this.i18n)}
							<h3>${this.t("settings.appNames")}</h3>
							<label class="preference"
								><span>${this.t("settings.appNamesText")}</span
								><office-ui-switch
									aria-label=${this.t("settings.appNames")}
									.checked=${this.showAppNames}
									@change=${(event) => this.dispatchEvent(new CustomEvent("teams-settings-app-names", { detail: { show: event.target.checked }, bubbles: true, composed: true }))}
								></office-ui-switch
							></label>
							<p class="description">${this.t("settings.appearanceNote")}</p>
						</section>
						<section
							id="panel-notifications"
							role="tabpanel"
							aria-labelledby="settings-notifications"
							?hidden=${!!this.query.trim() || this.category !== "notifications"}
						>
							<h2>${this.t("settings.notifications")}</h2>
							<h3>${this.t("settings.activityNotifications")}</h3>
							${notificationChoices(
      this.notificationSettings,
      desktopPermission(),
      {
        change: (detail) => this.dispatchEvent(
          new CustomEvent("teams-settings-notifications", {
            detail,
            bubbles: true,
            composed: true
          })
        ),
        requestPermission: () => {
          globalThis.Notification?.requestPermission().then(
            () => this.requestUpdate()
          );
        }
      },
      this.i18n
    )}
							<h3>${this.t("settings.followed")}</h3>
							<p class="description">${this.t("settings.followedNote")}</p>
							${["started", "replied"].map((key) => html`<label class="preference"><span>${this.t(key === "started" ? "followed.started" : "followed.replied")}</span><office-ui-switch aria-label=${this.t(key === "started" ? "followed.started" : "followed.replied")} .checked=${this.followSettings[key]} @change=${(event) => this.dispatchEvent(new CustomEvent("teams-settings-follow", { detail: { [key]: event.target.checked }, bubbles: true, composed: true }))}></office-ui-switch></label>`)}
						</section>
						<section
							id="panel-files"
							role="tabpanel"
							aria-labelledby="settings-files"
							?hidden=${!!this.query.trim() || this.category !== "files"}
						>
							<h2>${this.t("settings.files")}</h2>
							<h3>${this.t("settings.fileOpen")}</h3>
							<label
								>${this.t("settings.fileOpenLabel")}
								<select
									aria-label=${this.t("settings.fileOpenAria")}
									.value=${this.fileOpenPreference}
									@change=${(event) => this.dispatchEvent(new CustomEvent("teams-settings-file-open", { detail: { preference: event.target.value }, bubbles: true, composed: true }))}
								>
									<option value="teams">OpenTeams</option>
									<option value="browser">${this.t("settings.browser")}</option>
								</select></label
							>
							<p class="description">${this.t("settings.fileOpenNote")}</p>
						</section>
						<form
							id="panel-connection"
							role="tabpanel"
							aria-labelledby="settings-connection"
							?hidden=${!!this.query.trim() || this.category !== "connection"}
							@submit=${this.apply}
						>
							<h2>${this.t("settings.connection")}</h2>
							<p class="description">${this.t("settings.connectionNote")}</p>
							<label>
								<span>${this.t("settings.mode")}</span>
								<select id="mode" .value=${c.mode}>
									<option value="local" ?selected=${c.mode === "local"}>
										${this.t("settings.modeLocal")}
									</option>
									<option value="server" ?selected=${c.mode === "server"}>
										${this.t("settings.modeServer")}
									</option>
								</select>
							</label>
							<label>
								<span>${this.t("settings.syncUrl")}</span>
								<input
									id="sync"
									.value=${c.syncUrl ?? ""}
									placeholder="ws://localhost:8787/sync"
									spellcheck="false"
									autocomplete="off"
								/>
								<small>${this.t("settings.syncHint")}</small>
							</label>
							<label>
								<span>${this.t("settings.signalUrl")}</span>
								<input
									id="signal"
									.value=${c.signalingUrl ?? ""}
									placeholder="ws://localhost:8787/signal"
									spellcheck="false"
									autocomplete="off"
								/>
								<small>${this.t("settings.signalHint")}</small>
							</label>
							<label>
								<span>${this.t("settings.token")}</span>
								<input
									id="token"
									type="password"
									.value=${c.token ?? ""}
									placeholder=${this.t("settings.tokenPlaceholder")}
									autocomplete="off"
								/>
								<small>${this.t("settings.tokenHint")}</small>
							</label>
							<label>
								<span>${this.t("settings.iceServers")}</span>
								<textarea
									id="ice"
									spellcheck="false"
									.value=${iceToText(c)}
									placeholder="stun:stun.example.org:3478&#10;turn:turn.example.org:3478 user password"
								></textarea>
								<small>${this.t("settings.iceHint")}</small>
							</label>
							<label>
								<span>${this.t("settings.iceTransport")}</span>
								<select id="policy" .value=${c.iceTransportPolicy ?? "all"}>
									<option value="all">${this.t("settings.iceAll")}</option>
									<option value="relay" ?selected=${c.iceTransportPolicy === "relay"}>
										${this.t("settings.iceRelay")}
									</option>
								</select>
							</label>
							${this.issues.length ? html`<ul class="issues">
											${this.issues.map((i) => html`<li>${i}</li>`)}
										</ul>` : nothing}
							<div class="actions">
								<button type="button" @click=${this.close}>${this.t("common.cancel")}</button>
								<button type="submit" class="primary">${this.t("settings.apply")}</button>
							</div>
						</form>
					</div>
				</div>
			</dialog>
		`;
  }
}, defineTeamsSettings = definer("teams-settings", () => TeamsSettings, [defineSwitch]);
var safeStorage = {
  getItem(key) {
    try {
      return globalThis.localStorage?.getItem(key) ?? null;
    } catch {
      return null;
    }
  },
  setItem(key, value) {
    try {
      globalThis.localStorage?.setItem(key, value);
    } catch {
    }
  },
  // `storage` events fire in the other tabs of this origin, which is what shares a chosen status.
  subscribe(listener) {
    let target = globalThis, onStorage = (event) => {
      try {
        if (event.storageArea && event.storageArea !== globalThis.localStorage) return;
      } catch {
        return;
      }
      listener(event.key);
    };
    return target.addEventListener?.("storage", onStorage), () => target.removeEventListener?.("storage", onStorage);
  }
};
function loadIdentity() {
  try {
    let raw = JSON.parse(
      safeStorage.getItem("teams:identity") ?? "null"
    );
    if (raw && typeof raw.id == "string" && typeof raw.name == "string" && raw.name.trim())
      return { id: raw.id, name: raw.name };
  } catch {
  }
  return null;
}
var saveIdentity = (identity) => safeStorage.setItem("teams:identity", JSON.stringify(identity));
function loadConfig() {
  let raw = safeStorage.getItem("teams:config");
  if (!raw) return null;
  try {
    return parseServerConfig(JSON.parse(raw)).config;
  } catch {
    return null;
  }
}
var saveConfig = (config) => safeStorage.setItem("teams:config", JSON.stringify(config));

// raw-css:src/teams/app/teams-app.css?raw
var teams_app_default = ":host{height:100%;min-height:28em;font:var(--office-font-size) var(--office-font);color:var(--office-foreground);background:var(--office-background);display:block}:host([data-office-theme=dark]){--office-background:var(--office-teams-panel);--office-surface:var(--office-teams-bubble);--office-popover:var(--office-teams-panel)}:host([data-chat-density=compact]){--office-teams-message-gap:var(--office-space-1);--office-teams-message-padding:var(--office-space-1) var(--office-space-2)}@media (prefers-color-scheme:dark){:host(:not([data-office-theme=light])){--office-background:var(--office-teams-panel);--office-surface:var(--office-teams-bubble);--office-popover:var(--office-teams-panel)}}*,:before,:after{box-sizing:border-box}button{font:inherit;color:inherit;cursor:pointer}:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}.shell{grid-template-rows:auto minmax(0,1fr);height:100%;display:grid}.topbar{align-items:center;gap:var(--office-space-4);padding:var(--office-space-2) var(--office-space-4);background:var(--office-teams-rail);border-bottom:var(--office-border-width) solid var(--office-teams-divider);grid-template-columns:16em minmax(0,1fr) auto;display:grid}.brand{align-items:center;gap:var(--office-space-2);font-size:var(--office-font-size-lg);font-weight:var(--office-font-weight-bold);display:flex}.logo{border-radius:var(--office-radius-md);background:var(--office-teams-brand);width:1.8em;height:1.8em;color:var(--office-teams-brand-foreground);place-items:center;font-size:.85em;display:inline-grid}.search{justify-self:center;width:min(34em,100%);position:relative}.search input{width:100%;padding:var(--office-space-2) var(--office-space-4);border:var(--office-border-width) solid var(--office-field-border);border-radius:var(--office-radius-full);background:var(--office-background);color:inherit;font:inherit}.search-status{clip-path:inset(50%);white-space:nowrap;block-size:1px;inline-size:1px;position:absolute;overflow:hidden}.results{z-index:5;max-height:22em;padding:var(--office-space-1);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-popover);box-shadow:var(--office-shadow-teams);margin:0;list-style:none;position:absolute;inset-block-start:calc(100% + var(--office-space-1));inset-inline:0;overflow:auto}.results button{width:100%;padding:var(--office-space-2) var(--office-space-3);border-radius:var(--office-radius);text-align:start;background:0 0;border:0;display:grid}.results button:hover{background:var(--office-selected)}.results .in,.results .none{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm)}.results .none{padding:var(--office-space-3)}.snippet{text-overflow:ellipsis;white-space:nowrap;overflow:hidden}.me{align-items:center;gap:var(--office-space-3);display:flex}.me office-ui-menu-button::part(caret),.channel-head office-ui-menu-button::part(caret){display:none}.channel-head svg{fill:none;stroke:currentColor;width:1em;height:1em;stroke-width:var(--office-icon-stroke);stroke-linecap:round;stroke-linejoin:round}.body{grid-template-rows:minmax(0,1fr);grid-template-columns:auto 19em minmax(0,1fr);min-height:0;display:grid}.body>office-ui-app-rail{grid-area:1/1}.body>.side{grid-area:1/2}.body>.main{grid-area:1/3}.body>teams-settings{z-index:1;grid-area:1/2/auto/-1;min-width:0;min-height:0}.body>teams-settings:not([open]){display:none}.body>[inert]{visibility:hidden}.side{background:var(--office-teams-panel);border-inline-end:var(--office-border-width) solid var(--office-teams-divider);min-height:0;overflow:auto}.side h2{padding:var(--office-space-3) var(--office-space-4);font-size:var(--office-font-size-lg);margin:0}.main{flex-direction:column;min-width:0;min-height:0;display:flex}.popout-view{height:100%;min-height:0;display:flex}.popout-view teams-content-preview,.main office-ui-chat-list,.main office-ui-prejoin{flex:1}ul.plain{padding:0 var(--office-space-3);margin:0;list-style:none}ul.plain li{align-items:center;gap:var(--office-space-2);padding:var(--office-space-2) var(--office-space-2);display:flex}ul.plain li>:first-child:not(office-ui-avatar){flex:1}.hint{padding:0 var(--office-space-4);color:var(--office-teams-text-subtle)}.join{padding:var(--office-space-1) var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background)}.join.live{background:var(--office-call-live);color:var(--office-call-foreground);border-color:#0000}.channel-head{align-items:center;gap:var(--office-space-4);padding:var(--office-space-2) var(--office-space-5);border-bottom:var(--office-border-width) solid var(--office-teams-divider);flex-wrap:wrap;display:flex}.channel-head>button:not(.meet),.thread-head button{padding:var(--office-space-2) var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background)}.channel-head>button:hover:not(:disabled),.thread-head button:hover{background:var(--office-selected)}.channel-head>button:disabled{opacity:.5;cursor:default}.channel-head h1{font-size:var(--office-font-size-lg);white-space:nowrap;margin:0}.hash{color:var(--office-teams-text-subtle)}.tabs{gap:var(--office-space-1);display:flex}.tabs button{padding:var(--office-space-2) var(--office-space-3);border:0;border-bottom:var(--office-border-width-thick) solid transparent;background:0 0}.tabs button[aria-selected=true]{border-bottom-color:var(--office-teams-brand);font-weight:var(--office-font-weight-bold)}.topic{min-width:0;color:var(--office-teams-text-subtle);text-overflow:ellipsis;white-space:nowrap;flex:1;overflow:hidden}.people{align-items:center;gap:var(--office-space-0);display:flex}.more{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm);margin-inline-start:var(--office-space-1)}.meet{padding:var(--office-space-2) var(--office-space-4);border-radius:var(--office-radius-md);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);font-weight:var(--office-font-weight-bold);border:0}.meet:hover:not(:disabled){background:var(--office-teams-brand-hover)}.meet:disabled{opacity:.5;cursor:not-allowed}.callbar{padding:var(--office-space-2) var(--office-space-5);background:var(--office-call-live);color:var(--office-call-foreground);justify-content:space-between;align-items:center;display:flex}.callbar button{padding:0 var(--office-space-3);border:var(--office-border-width) solid currentColor;border-radius:var(--office-radius);background:0 0}.meeting{background:var(--office-call-background);grid-template-rows:auto minmax(0,1fr);height:100%;display:grid}.stage{grid-template-columns:minmax(0,1fr) auto;min-height:0;display:grid}.panel{background:var(--office-background);border-inline-start:var(--office-border-width) solid var(--office-teams-divider);flex-direction:column;width:22em;min-height:0;display:flex}.panel office-ui-chat-list{padding-inline:var(--office-space-3);flex:1}.panel office-ui-chat-composer{padding-inline:var(--office-space-3)}.people-panel h2{padding:var(--office-space-3) var(--office-space-4);font-size:var(--office-font-size-lg);margin:0}.welcome{background:var(--office-teams-panel);place-items:center;height:100%;display:grid}.welcome form{justify-items:center;gap:var(--office-space-3);width:min(24em,90%);padding:var(--office-space-6);border-radius:var(--office-radius-lg);background:var(--office-background);box-shadow:var(--office-shadow-teams);display:grid}.welcome h1{font-size:var(--office-font-size-xl);margin:0}.welcome p{color:var(--office-teams-text-subtle);margin:0}.welcome input{width:100%;padding:var(--office-space-3);border:var(--office-border-width) solid var(--office-field-border);border-radius:var(--office-radius);background:var(--office-field-background);color:inherit;font:inherit}.welcome button{width:100%;padding:var(--office-space-3);border-radius:var(--office-radius-md);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);font-weight:var(--office-font-weight-bold);border:0}.toast{z-index:10;padding:var(--office-space-2) var(--office-space-4);border-radius:var(--office-radius-md);background:var(--office-call-background);color:var(--office-call-foreground);position:fixed;inset-block-end:var(--office-space-4);inset-inline-start:50%;transform:translate(-50%)}.conversation-grid{flex:1;grid-template-columns:minmax(0,1fr);min-height:0;display:grid}.conversation-grid[data-thread=true]{grid-template-columns:minmax(0,1fr) minmax(18em,.8fr)}.conversation-main,.thread-pane{flex-direction:column;min-width:0;min-height:0;display:flex}.tab-conversation teams-channel-tab{flex:1;min-height:0}.thread-pane{border-inline-start:var(--office-border-width) solid var(--office-teams-divider)}.thread-head{justify-content:space-between;align-items:center;gap:var(--office-space-3);padding:var(--office-space-3);display:flex}.thread-head h2{margin:0;font-size:1em}.followed-threads{padding:var(--office-space-4);overflow:auto}.message-transfer{align-items:center;gap:var(--office-space-3);padding:var(--office-space-3);background:var(--office-teams-panel);border-block-end:var(--office-border-width) solid var(--office-teams-divider);flex-wrap:wrap;display:flex}.message-transfer span{overflow-wrap:anywhere;flex:1}.message-transfer button,.followed-threads button{font:inherit;color:inherit;background:var(--office-background);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);padding:var(--office-space-2) var(--office-space-3);cursor:pointer}.followed-threads ul{padding:0;list-style:none}.followed-threads fieldset{gap:var(--office-space-4);padding:var(--office-space-3);margin-block:var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);flex-wrap:wrap;display:flex}.followed-threads li{align-items:center;gap:var(--office-space-3);padding-block:var(--office-space-3);border-block-end:var(--office-border-width) solid var(--office-teams-divider);flex-wrap:wrap;display:flex}.followed-threads button:hover{background:var(--office-selected)}.followed-threads li button:first-child{gap:var(--office-space-2);text-align:start;overflow-wrap:anywhere;border-color:#0000;flex:1;min-width:0;display:grid}.followed-threads li[data-unread=true] button:first-child span{font-weight:var(--office-font-weight-bold)}@media (width<=56em){.conversation-grid[data-thread=true]{grid-template-columns:minmax(0,1fr)}.conversation-grid[data-thread=true] .conversation-main{display:none}}.tabs{flex:16em;min-width:0;overflow-x:auto}.channel-head>.back{display:none}@media (width<=56em){.brand{display:none}.topbar{gap:var(--office-space-2);grid-template-columns:minmax(0,1fr) auto}.search{width:100%}.channel-head{gap:var(--office-space-2);padding-inline:var(--office-space-3)}.channel-head>.back{border-color:#0000;display:inline-flex}.channel-head .topic,.channel-head .people{display:none}.channel-head .tabs{flex-basis:100%;order:1}.body{grid-template-rows:minmax(0,1fr) auto;grid-template-columns:minmax(0,1fr)}.body>office-ui-app-rail{grid-area:2/1}.body>.side,.body>.main,.body>teams-settings{grid-area:1/1}.side{border-inline-end:0}.shell[data-mobile-view=list] .main,.shell[data-mobile-view=content] .side{display:none}}@media (width<=56em) and (height<=30em){.topbar{padding-block:var(--office-space-1)}.channel-head{padding-block:var(--office-space-1);flex-wrap:nowrap}.channel-head .tabs{flex:1 1 0;order:0}.channel-head h1{font-size:var(--office-font-size)}}@media (pointer:coarse){.channel-head>button,.meet,.tabs button,.join,.thread-head button,.callbar button{min-width:var(--office-touch-target,44px);min-height:var(--office-touch-target,44px)}}:host([host-profile]) teams-profile-menu{display:none}.side>office-ui-activity-feed{height:100%}.activity-toasts{z-index:10;gap:var(--office-space-2);width:min(28em, calc(100% - var(--office-space-5)));pointer-events:none;flex-direction:column;display:flex;position:fixed;inset-block-start:8em;inset-inline-end:var(--office-space-4)}.activity-toast{align-items:center;gap:var(--office-space-3);padding:var(--office-space-2) var(--office-space-3) var(--office-space-2) var(--office-space-4);border-radius:var(--office-radius-md);background:var(--office-call-background);color:var(--office-call-foreground);box-shadow:var(--office-shadow-teams);pointer-events:auto;display:flex}@media (width<=40em){.activity-toasts{inset-block-start:4.6em;inset-inline:var(--office-space-2);width:auto}}.activity-toast .toast-text{flex-direction:column;flex:1;min-width:0;display:flex}.activity-toast .toast-text>*{text-overflow:ellipsis;white-space:nowrap;overflow:hidden}.activity-toast .toast-preview{opacity:.8;font-size:var(--office-font-size-sm)}.activity-toast button{padding:var(--office-space-1) var(--office-space-3);border-radius:var(--office-radius);color:inherit;font-weight:var(--office-font-weight-bold);background:0 0;border:0;flex:none}.activity-toast button:hover{background:var(--office-selected)}.activity-toast button svg{fill:none;stroke:currentColor;width:1em;height:1em;stroke-width:var(--office-icon-stroke);stroke-linecap:round;stroke-linejoin:round}@media (pointer:coarse){.activity-toast button{min-width:var(--office-touch-target,44px);min-height:var(--office-touch-target,44px)}}.calendar-back svg,.show-calendar svg,.group-mark svg,.chat-head .chat-people svg{fill:none;stroke:currentColor;width:1.25em;height:1.25em;stroke-width:var(--office-icon-stroke);stroke-linecap:round;stroke-linejoin:round;flex:none}.chat-head office-ui-avatar{flex:none}.group-mark{border-radius:var(--office-radius-full);background:var(--office-teams-bubble);width:2.3em;height:2.3em;color:var(--office-teams-brand-ink);flex:none;place-items:center;display:grid}.chat-head .chat-people{align-items:center;gap:var(--office-space-2);display:inline-flex}.empty-main{place-content:center;justify-items:center;gap:var(--office-space-3);padding:var(--office-space-6);color:var(--office-teams-text-subtle);text-align:center;flex:1;display:grid}.empty-main button{padding:var(--office-space-2) var(--office-space-4);border-radius:var(--office-radius-md);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);font:inherit;border:0}.main>office-ui-calendar-view{flex:1;min-height:0}.calendar-back{display:none}@media (width<=56em){.calendar-back{align-items:center;gap:var(--office-space-2);padding:var(--office-space-2) var(--office-space-3);border-block-end:var(--office-border-width) solid var(--office-teams-divider);display:flex}.calendar-back button{align-items:center;gap:var(--office-space-2);min-height:var(--office-touch-target,44px);padding:var(--office-space-2) var(--office-space-3);border-radius:var(--office-radius-md);background:0 0;border:0;display:inline-flex}.chat-head .chat-people{min-width:var(--office-touch-target,44px)}}.show-calendar{display:none}@media (width<=56em){.show-calendar{justify-content:center;align-items:center;gap:var(--office-space-2);width:calc(100% - 2 * var(--office-space-4));min-height:var(--office-touch-target,44px);margin:var(--office-space-3) var(--office-space-4);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);display:flex}}.shell:has(>.schema-banner){grid-template-rows:auto auto minmax(0,1fr)}.schema-banner{padding:var(--office-space-2) var(--office-space-4);border-block-end:var(--office-border-width) solid var(--office-teams-divider);background:var(--office-teams-panel);color:var(--office-foreground);font-size:var(--office-font-size-sm)}@media (forced-colors:active){.tabs button[aria-selected=true]{forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}}";

// src/teams/app/regions.ts
var focusMessage = (region) => region instanceof OfficeUiChatList && region.focusMessage(), TEAMS_REGIONS = [
  { selector: "office-ui-app-rail" },
  { selector: "office-ui-channel-list, office-ui-chat-sidebar" },
  { selector: "header.channel-head" },
  { selector: ".conversation-main office-ui-chat-list", focus: focusMessage },
  { selector: ".thread-pane office-ui-chat-list", focus: focusMessage },
  // The composer hands the keyboard to its message box, not to Attach or Send.
  { selector: "office-ui-chat-composer", entry: "textarea" }
];
function moveTeamsRegion(shell, event) {
  let direction = regionKeyDirection(event);
  return direction !== void 0 && !event.defaultPrevented ? moveRegionFocus(shell, TEAMS_REGIONS, direction) : false;
}

// src/teams/app/lifecycle.ts
function lifecycleListener(read, emit) {
  let client = null, status;
  return () => {
    let now = read();
    now.client !== client && (client = now.client, emit("teams-client-change", { client }), !client && status !== void 0 && status !== "disconnected" && emit("teams-status-change", { status: "disconnected", mode: null }), status = void 0);
    let next = now.state?.status;
    !now.state || next === void 0 || next === status || (status = next, emit("teams-status-change", { status: next, mode: now.state.mode }), next === "error" && emit("teams-error", {
      kind: "connection",
      error: new Error("The connection to the workspace server failed")
    }));
  };
}
function threadPane(state, client, openFile, close, highlightId = "", i18n = teamsI18n()) {
  let thread = state.thread;
  if (!thread) return nothing;
  let { t } = i18n;
  return html`<aside
		class="thread-pane"
		aria-label=${t("thread.title")}
		@keydown=${(event) => {
    if (event.key !== "Escape" || event.defaultPrevented || event.isComposing) return;
    let path = event.composedPath(), inHeader = path.some(
      (node) => node instanceof HTMLElement && node.matches(".thread-head")
    ), origin = path[0], inDraft = origin instanceof HTMLTextAreaElement, onMessage = origin instanceof HTMLElement && origin.hasAttribute("data-message-id") && !event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey;
    !inHeader && !inDraft && !onMessage || (event.preventDefault(), close());
  }}
	>
		<header class="thread-head">
			<h2 tabindex="-1" data-thread-heading>${t("thread.title")}</h2>
			<button
				type="button"
				@click=${() => client.followThread(state.selectedChannelId, thread.root.id, !state.threadFollowed)}
			>
				${t(state.threadFollowed ? "thread.unfollow" : "thread.follow")}
			</button>
			<button type="button" @click=${close}>${t("thread.close")}</button>
		</header>
		<office-ui-chat-list
			.messages=${[thread.root, ...thread.replies]}
			.pinnedIds=${state.pinned.map((p) => p.message.id)}
			self-id=${state.user.id}
			?moderator=${state.moderator}
			.highlightId=${highlightId}
			@office-chat-pin=${(e) => client.pinMessage(e.detail.messageId)}
			@office-chat-unpin=${(e) => client.unpinMessage(e.detail.messageId)}
			@office-chat-react=${(e) => client.toggleReaction(e.detail.messageId, e.detail.emoji)}
			@office-chat-reply=${(e) => client.startReply(e.detail.messageId)}
			@office-chat-edit=${(e) => client.startEdit(e.detail.messageId)}
			@office-chat-delete=${(e) => {
    confirmTeams({ t, host: e.target }, t(e.detail.moderation ? "chat.confirmHide" : "chat.confirmDelete"), { confirmKey: "chat.delete", danger: true }).then((ok) => ok && client.deleteMessage(e.detail.messageId));
  }}
			@office-chat-open-file=${(e) => openFile(e.detail.attachment)}
		></office-ui-chat-list>
		<office-ui-chat-composer
			.focusShortcut=${ true}
			.typing=${state.typing}
			.replyingTo=${state.replyingTo?.authorName ?? null}
			.editing=${state.editing !== null}
			.value=${state.draft.text}
			.files=${state.draft.files}
			.missingFiles=${state.draft.missingFiles}
			.mentionTargets=${state.mentionTargets}
			@office-chat-draft=${(e) => client.setDraft(e.detail)}
			placeholder=${t("thread.replyPlaceholder")}
			@office-chat-typing=${() => client.notifyTyping()}
			@office-chat-cancel=${() => client.cancelCompose()}
			@office-chat-send=${(e) => {
    let current = client.getState();
    !current.editing && !current.replyingTo && client.startReply(thread.root.id), client.send(e.detail);
  }}
		></office-ui-chat-composer>
	</aside>`;
}

// src/teams/app/list-focus.ts
function restoreListFocus(trigger) {
  if (!(trigger instanceof HTMLElement)) return;
  let row = trigger.closest("li"), previous = row?.previousElementSibling, list = trigger.closest("section");
  requestAnimationFrame(() => {
    ((row?.isConnected ? row : previous)?.querySelector("button") ?? list?.querySelector("h1"))?.focus();
  });
}

// src/teams/app/followed-threads.ts
function followedThreads(state, client, open, unreadOnly, filter, i18n = teamsI18n()) {
  let { t, tn } = i18n, preview = ({ root }) => root.text || root.attachments[0]?.name || t("followed.sharedFile"), threads = state.followedThreads.filter((thread) => !unreadOnly || thread.unread > 0);
  return html`<section class="followed-threads" aria-label=${t("followed.title")}>
		<h1 tabindex="-1">${t("followed.title")}</h1>
		<p>${t("followed.intro")}</p>
		<fieldset>
			<legend>${t("followed.autoFollow")}</legend>
			<label
				><input
					type="checkbox"
					.checked=${state.threadFollowSettings.started}
					@change=${(event) => client.setThreadFollowSettings({ started: event.target.checked })}
				/>
				${t("followed.started")}</label
			>
			<label
				><input
					type="checkbox"
					.checked=${state.threadFollowSettings.replied}
					@change=${(event) => client.setThreadFollowSettings({ replied: event.target.checked })}
				/>
				${t("followed.replied")}</label
			>
		</fieldset>
		<label
			><input
				type="checkbox"
				.checked=${unreadOnly}
				@change=${(event) => filter(event.target.checked)}
			/>
			${t("followed.unreadOnly")}</label
		>
		<ul>
			${threads.length ? threads.map((thread, index) => {
    let channelLabel = `followed-channel-${index}`, threadLabel = `followed-preview-${index}`, description = `${channelLabel} ${threadLabel}`;
    return html`<li data-unread=${String(thread.unread > 0)}>
								<button
									type="button"
									@click=${() => open(thread)}
									aria-label=${t("followed.open", {
      channel: thread.channelName,
      text: thread.root.deleted ? t("followed.deletedMessage") : preview(thread)
    })}
								>
									<strong id=${channelLabel}># ${thread.channelName}</strong
									><span id=${threadLabel}
										>${thread.root.deleted ? t("chat.deleted") : preview(thread)}</span
									>
									<small
										>${tn("chat.replies", thread.replyCount)} ·
										${new Date(thread.updatedAt).toLocaleString(i18n.intl)}</small
									></button
								><span
									>${thread.unread > 0 ? t("followed.unreadCount", { count: thread.unread }) : t("followed.read")}</span
								><button
									type="button"
									aria-describedby=${description}
									@click=${(event) => {
      unreadOnly && restoreListFocus(event.currentTarget), client.markThreadRead(thread.channelId, thread.root.id, thread.unread > 0);
    }}
								>
									${t(thread.unread > 0 ? "activity.markRead" : "activity.markUnread")}</button
								><button
									type="button"
									aria-describedby=${description}
									@click=${(event) => {
      restoreListFocus(event.currentTarget), client.followThread(thread.channelId, thread.root.id, false);
    }}
								>
									${t("thread.unfollow")}
								</button>
							</li>`;
  }) : html`<li>${t(unreadOnly ? "followed.noneUnread" : "followed.none")}</li>`}
		</ul>
	</section>`;
}
function draftList(state, client, open, i18n = teamsI18n()) {
  let { t, tn } = i18n;
  return html`<section class="followed-threads" aria-label=${t("drafts.title")}>
		<h1 tabindex="-1">${t("drafts.title")}</h1>
		<p>${t("drafts.intro")}</p>
		<ul>
			${state.drafts.length ? state.drafts.map((draft, index) => {
    let channel = state.channels.find((item) => item.id === draft.context.channelId), chat = state.chats.find((item) => item.id === draft.context.channelId), name = chat?.title ?? channel?.name;
    if (name === void 0) return nothing;
    let text = draft.text.trim(), body = text || (draft.files[0]?.name ?? draft.missingFiles[0] ?? t("drafts.attachments")), locationId = `draft-location-${index}`, previewId = `draft-preview-${index}`;
    return html`<li>
								<button
									type="button"
									aria-label=${t("drafts.resume", {
      channel: name,
      text: text.slice(0, 80) || body
    })}
									@click=${() => open(draft.context)}
								>
									<strong id=${locationId}>${chat ? name : `# ${name}`}</strong
									><span id=${previewId}>${body}</span
									><small
										>${draft.context.editId ? t("drafts.edit") : draft.context.threadId ? t("drafts.threadReply") : t(chat ? "rail.chat" : "drafts.newPost")}
										·
										${tn("drafts.attachmentCount", draft.files.length + draft.missingFiles.length)}</small
									></button
								><button
									type="button"
									aria-describedby=${`${locationId} ${previewId}`}
									@click=${async (event) => {
      let trigger = event.currentTarget;
      !(trigger instanceof HTMLButtonElement) || !await confirmTeams(
        { t, host: trigger },
        t("drafts.confirmDiscard"),
        {
          confirmKey: "common.discard",
          danger: true
        }
      ) || (restoreListFocus(trigger), client.discardDraft(draft.context));
    }}
								>
									${t("drafts.discard")}
								</button>
							</li>`;
  }) : html`<li>${t("drafts.none")}</li>`}
		</ul>
	</section>`;
}
var MARKER = "openteams-file";
function filePopoutUrl(detail, pageUrl) {
  let url = contentUrl(detail.url, pageUrl), attachment = sanitizeAttachment(detail.attachment);
  if (!url || !attachment) return null;
  let page = new URL(pageUrl);
  return page.searchParams.set(MARKER, "1"), page.hash = encodeURIComponent(JSON.stringify({ attachment, url })), page.hash.length > 32768 ? null : page.href;
}
function filePopoutDetail(pageUrl) {
  try {
    let page = new URL(pageUrl);
    if (page.searchParams.get(MARKER) !== "1" || page.hash.length > 32768) return null;
    let raw = JSON.parse(decodeURIComponent(page.hash.slice(1))), attachment = sanitizeAttachment(raw.attachment), url = contentUrl(typeof raw.url == "string" ? raw.url : void 0, pageUrl);
    return attachment && url ? { attachment, url } : null;
  } catch {
    return null;
  }
}
function messageTransfers(state, client, i18n = teamsI18n()) {
  let { t } = i18n;
  return state.messageTransfers.filter((transfer) => transfer.context.channelId === state.selectedChannelId).map(
    (transfer) => html`<div class="message-transfer" role="status">
					<span
						>${t("transfer.status", {
      kind: t(
        transfer.context.threadId || transfer.context.replyTo ? "transfer.threadReply" : "transfer.channelPost"
      ),
      file: transfer.progress.fileName,
      completed: transfer.progress.completed,
      total: transfer.progress.total
    })}</span
					><progress
						aria-label=${t("transfer.progress")}
						max=${transfer.progress.total}
						value=${transfer.progress.completed}
					></progress
					><button type="button" @click=${() => client.cancelSend(transfer.id)}>
						${t("transfer.cancel")}
					</button>
				</div>`
  );
}

// raw-css:src/teams/app/profile-menu.css?raw
var profile_menu_default = ":host{font:inherit;color:inherit;display:inline-flex}.profile{padding:var(--office-space-1);border-radius:var(--office-radius-full);cursor:pointer;background:0 0;border:0;align-items:center;display:inline-flex}.profile:hover{background:var(--office-selected)}[popover]{min-width:20em;max-width:90vw;max-height:min(80vh,40em);padding:var(--office-space-4);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-popover);color:var(--office-foreground);box-shadow:var(--office-shadow-teams);overflow:auto}.identity{gap:var(--office-space-3);margin-bottom:var(--office-space-4);align-items:center;display:flex}.identity strong{overflow-wrap:anywhere}label{gap:var(--office-space-2);margin-bottom:var(--office-space-3);display:grid}.who{min-width:0;display:grid}.status-line,.message,.hint{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm);overflow-wrap:anywhere}.hint:empty{display:none}.actions{gap:var(--office-space-2);margin-bottom:var(--office-space-3);flex-wrap:wrap;display:flex}.actions button,.account button{padding:var(--office-space-2) var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);color:inherit;font:inherit;cursor:pointer}.actions button:hover:not(:disabled),.account button:hover{background:var(--office-selected)}.actions button:disabled{opacity:.5;cursor:default}@media (pointer:coarse){.actions button,.account button,select,input{min-height:var(--office-touch-target,44px)}}.account{justify-content:space-between;align-items:center;gap:var(--office-space-2);margin-bottom:var(--office-space-3);color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm);overflow-wrap:anywhere;flex-wrap:wrap;display:flex}input,select{font:inherit;padding:var(--office-space-2);color:inherit;border:var(--office-border-width) solid var(--office-field-border);border-radius:var(--office-radius);background:var(--office-field-background)}select:disabled{opacity:.6}.connection{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-sm);margin-bottom:0}:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}";

// src/teams/app/profile-menu.ts
var STATUS_KEY = {
  available: "status.available",
  busy: "status.busy",
  dnd: "status.dnd",
  brb: "status.brb",
  away: "status.away",
  offline: "status.offline"
}, CONNECTION_KEY = {
  connecting: "connection.connecting",
  connected: "connection.connected",
  disconnected: "connection.disconnected",
  error: "connection.error"
}, DURATION_KEY = {
  never: "duration.never",
  "30m": "duration.30m",
  "1h": "duration.1h",
  "2h": "duration.2h",
  today: "duration.today",
  week: "duration.week"
};
function untilLabel(at, i18n = teamsI18n()) {
  if (at === null) return "";
  let { t, intl } = i18n, d = new Date(at), today = (/* @__PURE__ */ new Date()).toDateString();
  if (d.getHours() === 0 && d.getMinutes() === 0) {
    let lastDay = new Date(at - 1);
    return lastDay.toDateString() === today ? t("profile.untilEndToday") : t("profile.untilEndDay", {
      day: lastDay.toLocaleDateString(intl, { weekday: "long" })
    });
  }
  let time = d.toLocaleTimeString(intl, { hour: "numeric", minute: "2-digit" });
  return d.toDateString() === today ? t("profile.until", { time }) : t("profile.untilDayTime", { day: d.toLocaleDateString(intl, { weekday: "long" }), time });
}
var TeamsProfileMenu = class extends TeamsLitElement {
  static styles = unsafeCSS(withTokens(profile_menu_default));
  static properties = {
    state: { attribute: false },
    account: { type: String },
    open: { state: true },
    draft: { state: true },
    resetAfter: { state: true },
    clearAfter: { state: true }
  };
  constructor() {
    super(), this.state = null, this.account = "", this.open = false, this.draft = null, this.resetAfter = "never", this.clearAfter = "never";
  }
  willUpdate(changed) {
    let old = changed.get("state");
    old && old.user.id !== this.state?.user.id && this.renderRoot.querySelector("[popover]")?.hidePopover();
  }
  toggle() {
    let panel = this.renderRoot.querySelector("[popover]");
    toggleAnchoredPopover(panel, this.renderRoot.querySelector("button")) && panel.querySelector("select")?.focus();
  }
  fire(name, detail) {
    this.dispatchEvent(new CustomEvent(name, { detail, bubbles: true, composed: true }));
  }
  saveMessage() {
    this.fire("teams-profile-message", {
      message: this.draft ?? this.state?.presence.message ?? "",
      duration: this.clearAfter
    }), this.draft = null;
  }
  durationOptions(selected) {
    return STATUS_DURATIONS.map(
      (value) => html`<option value=${value} ?selected=${selected === value}>
					${this.t(DURATION_KEY[value])}
				</option>`
    );
  }
  idleLabel(minutes) {
    return minutes === 0 ? this.t("duration.never") : this.tn("profile.idleMinutes", minutes);
  }
  render() {
    let state = this.state;
    if (!state) return nothing;
    let { presence } = state;
    return html`<button
				type="button"
				class="profile"
				aria-label=${this.t("profile.for", { name: state.user.name })}
				aria-expanded=${String(this.open)}
				aria-haspopup="dialog"
				aria-controls="profile"
				@click=${this.toggle}
			>
				<office-ui-avatar
					name=${state.user.name}
					seed=${state.user.id}
					presence=${state.availability}
				></office-ui-avatar>
			</button>
			<div
				id="profile"
				popover="auto"
				role="dialog"
				aria-label=${this.t("profile.yours")}
				@keydown=${(event) => {
      event.key !== "Escape" || event.isComposing || (event.preventDefault(), this.renderRoot.querySelector("[popover]")?.hidePopover(), this.renderRoot.querySelector("button")?.focus());
    }}
				@toggle=${() => {
      let panel = this.renderRoot.querySelector("[popover]");
      this.open = panel.matches(":popover-open"), !this.open && panel.contains(this.shadowRoot?.activeElement ?? null) && this.renderRoot.querySelector("button")?.focus();
    }}
			>
				<div class="identity">
					<office-ui-avatar
						size="lg"
						name=${state.user.name}
						seed=${state.user.id}
						presence=${state.availability}
					></office-ui-avatar>
					<div class="who">
						<strong>${state.user.name}</strong>
						<span class="status-line"
							>${state.presence.activity === "meeting" ? this.t("presence.inMeeting") : this.t(STATUS_KEY[state.availability])}${state.presence.idle && state.presence.status === "available" && !state.presence.activity ? ` ${this.t("profile.idle")}` : ""}</span
						>
						${presence.message ? html`<span class="message">${presence.message}</span>` : nothing}
					</div>
				</div>
				<label
					>${this.t("profile.availability")}<select
						.value=${presence.status}
						@change=${(event) => {
      let availability = event.target.value;
      isPresenceStatus(availability) && this.fire("teams-profile-status", { availability, duration: this.resetAfter });
    }}
					>
						${PRESENCE_STATUSES.map((value) => html`<option value=${value} ?selected=${presence.status === value}>${this.t(STATUS_KEY[value])}</option>`)}
					</select></label
				>
				<label
					>${this.t("profile.resetAfter")}<select
						name="status-duration"
						@change=${(event) => {
      let duration = event.target.value;
      isStatusDuration(duration) && (this.resetAfter = duration, this.fire("teams-profile-status", { availability: presence.status, duration }));
    }}
					>
						${this.durationOptions(this.resetAfter)}
					</select>
					<span class="hint">${untilLabel(presence.statusExpiresAt, this.i18n)}</span></label
				>
				<label
					>${this.t("profile.statusMessage")}<input
						type="text"
						name="message"
						maxlength=${MAX_STATUS_MESSAGE_CHARS}
						placeholder=${this.t("profile.messagePlaceholder")}
						.value=${this.draft ?? presence.message}
						@input=${(event) => this.draft = event.target.value}
						@keydown=${(event) => {
      event.key !== "Enter" || event.isComposing || (event.preventDefault(), this.saveMessage());
    }}
					/>
					<span class="hint">${untilLabel(presence.messageExpiresAt, this.i18n)}</span></label
				>
				<label
					>${this.t("profile.clearAfter")}<select
						name="message-duration"
						@change=${(event) => {
      let duration = event.target.value;
      isStatusDuration(duration) && (this.clearAfter = duration);
    }}
					>
						${this.durationOptions(this.clearAfter)}
					</select></label
				>
				<div class="actions">
					<button type="button" @click=${this.saveMessage}>${this.t("profile.saveMessage")}</button>
					<button
						type="button"
						?disabled=${!presence.message && !this.draft}
						@click=${() => {
      this.draft = "", this.saveMessage();
    }}
					>
						${this.t("profile.clearMessage")}
					</button>
				</div>
				<label
					>${this.t("profile.awayAfter")}<select
						name="idle"
						@change=${(event) => {
      let minutes = Number(event.target.value);
      IDLE_MINUTE_CHOICES.includes(minutes) && this.fire("teams-profile-idle", { minutes });
    }}
					>
						${IDLE_MINUTE_CHOICES.map((minutes) => html`<option value=${minutes} ?selected=${presence.idleMinutes === minutes}>${this.idleLabel(minutes)}</option>`)}
					</select></label
				>
				${this.account ? html`<div class="account">
								<span>${this.t("signIn.signedInAs", { id: this.account })}</span>
								<button
									type="button"
									name="sign-out"
									@click=${() => this.fire("teams-sign-out", {})}
								>
									${this.t("signIn.signOut")}
								</button>
							</div>` : nothing}
				<p class="connection">
					${this.t(state.mode === "local" ? "profile.localWorkspace" : "profile.workspaceServer")}:
					${this.t(CONNECTION_KEY[state.status])}
				</p>
			</div>`;
  }
}, defineTeamsProfileMenu = definer("teams-profile-menu", () => TeamsProfileMenu);

// src/teams/app/sign-in-strings.ts
function signInErrorText(reason, retryAfterSec, i18n = teamsI18n()) {
  switch (reason) {
    case "credentials":
      return i18n.t("signIn.error.credentials");
    case "rate-limited":
      return retryAfterSec ? i18n.t("signIn.error.rateLimited", { seconds: retryAfterSec }) : i18n.t("signIn.error.rateLimitedMinute");
    case "network":
      return i18n.t("signIn.error.network");
    default:
      return i18n.t("signIn.error.server");
  }
}

// src/teams/app/sign-in-flow.ts
var PROBE_AFTER_MS = 4e3, PROBE_AGAIN_MS = 15e3, MAX_TIMER_MS = 2 ** 31 - 1, SignInFlow = class {
  constructor(host) {
    this.host = host;
  }
  host;
  phase = "open";
  session = null;
  /** Kept across a re-prompt so the person only retypes the password. */
  userId = "";
  notice = "";
  error = "";
  busy = false;
  retryAfterSec = 0;
  accounts = /* @__PURE__ */ new Map();
  probing = "";
  expiryTimer;
  checkTimer;
  checking = false;
  generation = 0;
  i18n() {
    return this.host.i18n?.() ?? teamsI18n();
  }
  key(config) {
    return `${serverOrigin(config) ?? ""}|${config.token ?? ""}`;
  }
  /**
   * Whether the client must wait: true while the server is being asked and while the sign-in
   * screen is showing. Call it from every (re)start with the settings-derived config.
   */
  gate(config) {
    if (config.mode !== "server" || config.sessionToken || !serverOrigin(config))
      return this.phase = "open", false;
    if (this.session)
      return this.phase = "open", false;
    let key = this.key(config), known = this.accounts.get(key);
    if (known === false)
      return this.phase = "open", false;
    if (known === true)
      return this.phase = "required", true;
    if (this.phase = "checking", this.probing !== key) {
      this.probing = key;
      let generation = this.generation;
      probeTeamsAccounts(config).then((accounts) => {
        generation !== this.generation || this.probing !== key || (this.probing = "", accounts !== null && this.accounts.set(key, accounts), this.phase = accounts ? "required" : "open", this.host.changed());
      });
    }
    return true;
  }
  /** The config to start the client with: the session, when there is one, rides along. */
  apply(config) {
    return this.session && !config.sessionToken ? { ...config, sessionToken: this.session.token } : config;
  }
  async submit(config, userId, credential) {
    if (this.busy) return;
    let id = userId.trim();
    this.userId = id, this.error = "", this.retryAfterSec = 0, this.busy = true, this.host.changed();
    try {
      let session = await requestTeamsSession(config, { userId: id, credential });
      this.session = session, this.userId = session.userId, this.notice = "", this.phase = "open", this.armExpiry(session), this.host.emit("teams-signed-in", { userId: session.userId, expiresAt: session.expiresAt });
    } catch (error) {
      let failure = error instanceof TeamsSignInError ? error : null;
      this.error = signInErrorText(
        failure?.reason ?? "server",
        failure?.retryAfterSec,
        this.i18n()
      ), this.retryAfterSec = failure?.retryAfterSec ?? 0;
    } finally {
      this.busy = false, this.host.changed();
    }
  }
  /** The session no longer works: back to the sign-in screen, keeping the user id. */
  expire(message) {
    this.session && (this.drop(), this.notice = message, this.host.emit("teams-session-ended", { userId: this.userId }), this.host.changed());
  }
  async signOut(config) {
    let session = this.session;
    session && (this.drop(), this.userId = "", this.notice = this.i18n().t("signIn.signedOut"), this.host.emit("teams-signed-out", { userId: session.userId }), this.host.changed(), await signOutTeamsSession(config, session.token));
  }
  /** Feed the connection status after every render; a session that stays unusable is checked. */
  watchConnection(connected, config) {
    if (this.session) {
      if (connected) {
        clearTimeout(this.checkTimer), this.checkTimer = void 0;
        return;
      }
      this.checkTimer !== void 0 || this.checking || this.scheduleCheck(config, PROBE_AFTER_MS);
    }
  }
  scheduleCheck(config, delay) {
    let session = this.session;
    session && (this.checkTimer = setTimeout(() => {
      this.checkTimer = void 0, this.checking = true, checkTeamsSession(config, session.token).then((result) => {
        this.checking = false, this.session === session && (result === "rejected" ? this.expire(this.i18n().t("signIn.ended")) : this.scheduleCheck(config, PROBE_AGAIN_MS));
      });
    }, delay));
  }
  armExpiry(session) {
    clearTimeout(this.expiryTimer);
    let wait = Math.min(Math.max(session.expiresAt - Date.now(), 0), MAX_TIMER_MS);
    this.expiryTimer = setTimeout(() => {
      this.session === session && this.expire(this.i18n().t("signIn.expired"));
    }, wait);
  }
  drop() {
    this.session = null, this.error = "", this.retryAfterSec = 0, clearTimeout(this.expiryTimer), clearTimeout(this.checkTimer), this.checkTimer = void 0, this.phase = "required";
  }
  /** Forget everything (the element is leaving the page). */
  dispose() {
    this.generation++, this.probing = "", clearTimeout(this.expiryTimer), clearTimeout(this.checkTimer), this.checkTimer = void 0;
  }
};

// raw-css:src/teams/app/teams-sign-in.css?raw
var teams_sign_in_default = ":host{background:var(--office-teams-panel);height:100%;color:var(--office-foreground);font:inherit;place-items:center;display:grid}.card{justify-items:center;gap:var(--office-space-3);width:min(24em,90%);padding:var(--office-space-6);border-radius:var(--office-radius-lg);background:var(--office-background);box-shadow:var(--office-shadow-teams);display:grid}.logo{border-radius:var(--office-radius-md);background:var(--office-teams-brand);width:2.4em;height:2.4em;color:var(--office-teams-brand-foreground);place-items:center;display:inline-grid}h1{font-size:var(--office-font-size-xl);margin:0}p{text-align:center;overflow-wrap:anywhere;margin:0}.muted{color:var(--office-teams-text-subtle)}label{gap:var(--office-space-2);width:100%;display:grid}input{box-sizing:border-box;width:100%;padding:var(--office-space-3);border:var(--office-border-width) solid var(--office-field-border);border-radius:var(--office-radius);background:var(--office-field-background);color:inherit;font:inherit}input:focus-visible,button:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}.error{color:var(--office-danger)}button{width:100%;padding:var(--office-space-3);border-radius:var(--office-radius-md);background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);font:inherit;font-weight:var(--office-font-weight-bold);cursor:pointer;border:0}button:disabled{opacity:.6;cursor:not-allowed}";

// src/teams/app/teams-sign-in.ts
var TeamsSignIn = class extends TeamsLitElement {
  static styles = unsafeCSS(withTokens(teams_sign_in_default));
  static properties = {
    userId: { type: String },
    notice: { type: String },
    error: { type: String },
    retryAfter: { type: Number },
    busy: { type: Boolean },
    checking: { type: Boolean },
    wait: { state: true }
  };
  timer;
  constructor() {
    super(), this.userId = "", this.notice = "", this.error = "", this.retryAfter = 0, this.busy = false, this.checking = false, this.wait = 0;
  }
  willUpdate(changed) {
    !changed.has("retryAfter") && !changed.has("error") || (clearInterval(this.timer), this.wait = this.error ? this.retryAfter : 0, !(this.wait <= 0) && (this.timer = setInterval(() => {
      this.wait = Math.max(0, this.wait - 1), this.wait === 0 && clearInterval(this.timer);
    }, 1e3)));
  }
  updated(changed) {
    changed.has("busy") && !this.busy && this.error && this.renderRoot.querySelector('input[name="credential"]')?.focus();
  }
  disconnectedCallback() {
    clearInterval(this.timer), super.disconnectedCallback();
  }
  submit(event) {
    if (event.preventDefault(), this.busy || this.wait > 0) return;
    let form = event.target, data = new FormData(form), userId = String(data.get("user") ?? "").trim(), credential = String(data.get("credential") ?? "");
    form.elements.namedItem("credential").value = "", !(!userId || !credential) && this.dispatchEvent(
      new CustomEvent("teams-sign-in-submit", {
        detail: { userId, credential },
        bubbles: true,
        composed: true
      })
    );
  }
  render() {
    if (this.checking)
      return html`<div class="card" role="status" aria-live="polite">
				<span class="logo" aria-hidden="true">T</span>
				<p class="muted">${this.t("signIn.checking")}</p>
			</div>`;
    let locked = this.busy || this.wait > 0, error = this.error && this.wait > 0 && this.retryAfter > 0 ? this.t("signIn.error.rateLimited", { seconds: this.wait }) : this.error;
    return html`<form class="card" @submit=${this.submit} aria-busy=${String(this.busy)}>
			<span class="logo" aria-hidden="true">T</span>
			<h1>${this.t("signIn.title")}</h1>
			<p class="muted">${this.notice || this.t("signIn.intro")}</p>
			<label
				>${this.t("signIn.userLabel")}<input
					name="user"
					autocomplete="username"
					autocapitalize="none"
					spellcheck="false"
					maxlength="64"
					required
					.value=${this.userId}
					?disabled=${this.busy}
			/></label>
			<label
				>${this.t("signIn.credentialLabel")}<input
					name="credential"
					type="password"
					autocomplete="current-password"
					required
					?disabled=${this.busy}
			/></label>
			${error ? html`<p class="error" role="alert">${error}</p>` : nothing}
			<button type="submit" ?disabled=${locked}>
				${this.t(this.busy ? "signIn.submitting" : "signIn.submit")}
			</button>
		</form>`;
  }
}, defineTeamsSignIn = definer("teams-sign-in", () => TeamsSignIn);

// raw-css:src/teams/app/pinned-bar.css?raw
var pinned_bar_default = ":host{font:inherit;color:inherit;flex:none;display:block}*,:before,:after{box-sizing:border-box}section{background:var(--office-teams-panel);border-block-end:var(--office-border-width) solid var(--office-teams-divider)}button{font:inherit;color:inherit;cursor:pointer;background:0 0;border:0}.summary{align-items:center;gap:var(--office-space-2);padding:var(--office-space-1) var(--office-space-3);display:flex}.summary button{min-height:2.2em}.latest,.count,.unpin{border-radius:var(--office-radius)}.count,.unpin{padding:var(--office-space-1) var(--office-space-3)}.latest{align-items:center;gap:var(--office-space-2);min-width:0;padding:var(--office-space-1) var(--office-space-2);text-align:start;flex:1;display:flex}button:hover{background:var(--office-selected)}.mark{color:var(--office-teams-brand-ink);flex:none;display:inline-grid}svg{fill:none;stroke:currentColor;width:1.1em;height:1.1em;stroke-width:var(--office-icon-stroke);stroke-linecap:round;stroke-linejoin:round}.text{min-width:0;color:var(--office-teams-text-subtle);text-overflow:ellipsis;white-space:nowrap;overflow:hidden}.count{color:var(--office-teams-brand-ink);font-weight:var(--office-font-weight-bold);flex:none}ul{gap:var(--office-space-1);max-height:14em;padding:0 var(--office-space-3) var(--office-space-2);margin:0;list-style:none;display:grid;overflow:auto}li{align-items:center;gap:var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);display:flex}.jump{gap:var(--office-space-0);min-width:0;padding:var(--office-space-2) var(--office-space-3);border-radius:var(--office-radius-md);text-align:start;flex:1;display:grid}.by{color:var(--office-teams-text-subtle);font-size:var(--office-font-size-xs)}.unpin{flex:none;margin-inline-end:var(--office-space-2)}:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}@media (pointer:coarse){.summary button,.jump,.unpin{min-height:var(--office-touch-target,44px)}.unpin{min-width:var(--office-touch-target,44px)}}";

// src/teams/app/pinned-bar.ts
var SNIPPET = 140, snippet = (m, attachment) => {
  let text = m.text.replace(/\s+/gu, " ").trim();
  return text ? text.length > SNIPPET ? `${text.slice(0, SNIPPET)}...` : text : m.attachments[0]?.name ?? attachment;
}, TeamsPinnedBar = class extends TeamsLitElement {
  static styles = unsafeCSS(withTokens(pinned_bar_default));
  static properties = { pinned: { attribute: false }, expanded: { state: true } };
  constructor() {
    super(), this.pinned = [], this.expanded = false;
  }
  emit(name, messageId) {
    this.dispatchEvent(
      new CustomEvent(name, { detail: { messageId }, bubbles: true, composed: true })
    );
  }
  unpin(event, messageId) {
    event.detail === 0 && this.pinned.length > 1 && this.renderRoot.querySelector(".count")?.focus(), this.emit("teams-pinned-unpin", messageId);
  }
  render() {
    let [latest] = this.pinned;
    return latest ? html`
			<section aria-label=${this.t("pinned.messages")}>
				<div class="summary">
					<button
						type="button"
						class="latest"
						@click=${() => this.emit("teams-pinned-open", latest.message.id)}
					>
						<span class="mark">${icon("pin")}</span>
						<strong>${latest.message.authorName}</strong>
						<span class="text">${snippet(latest.message, this.t("pinned.attachment"))}</span>
					</button>
					<button
						type="button"
						class="count"
						aria-expanded=${String(this.expanded)}
						aria-controls=${this.expanded ? "pins" : nothing}
						@click=${() => this.expanded = !this.expanded}
					>
						${this.t("pinned.count", { count: this.pinned.length })}
					</button>
				</div>
				${this.expanded ? html`<ul
								id="pins"
								@keydown=${(event) => {
      event.key === "Escape" && (event.preventDefault(), this.expanded = false, this.renderRoot.querySelector(".count")?.focus());
    }}
							>
								${this.pinned.map((pin) => {
      let preview = snippet(pin.message, this.t("pinned.attachment"));
      return html`<li>
										<button
											type="button"
											class="jump"
											@click=${() => this.emit("teams-pinned-open", pin.message.id)}
										>
											<strong>${pin.message.authorName}</strong>
											<span class="text">${preview}</span>
											<span class="by">${this.t("pinned.by", { name: pin.pinnedByName })}</span>
										</button>
										<button
											type="button"
											class="unpin"
											aria-label=${`${this.t("pinned.unpinFrom", { name: pin.message.authorName })}: ${preview}`}
											title=${this.t("chat.unpin")}
											@click=${(event) => this.unpin(event, pin.message.id)}
										>
											${this.t("chat.unpin")}
										</button>
									</li>`;
    })}
							</ul>` : nothing}
			</section>
		` : nothing;
  }
}, defineTeamsPinnedBar = definer("teams-pinned-bar", () => TeamsPinnedBar);

// src/teams/app/activity.ts
var ACTIVITY_EVENTS = ["pointerdown", "pointermove", "keydown", "wheel", "touchstart"];
function watchActivity(target, onActivity, throttleMs = 1e3, now = Date.now) {
  let last = Number.NEGATIVE_INFINITY, handler = () => {
    let t = now();
    t - last < throttleMs || (last = t, onActivity());
  };
  for (let name of ACTIVITY_EVENTS) target.addEventListener(name, handler, { passive: true });
  return () => {
    for (let name of ACTIVITY_EVENTS) target.removeEventListener(name, handler);
  };
}

// src/teams/app/notify-delivery.ts
function deliverNotification(item, settings, env, actions, i18n = teamsI18n()) {
  let result = "none";
  return env.hidden() ? env.permission() === "granted" && (env.show(
    describeActivityIn(item, i18n),
    { body: item.preview, tag: item.id },
    () => actions.open(item)
  ), result = "desktop") : (actions.toast(item), result = "toast"), result !== "none" && settings.sound && env.beep(), result;
}
function chime() {
  try {
    let Context = globalThis.AudioContext ?? globalThis.webkitAudioContext;
    if (!Context) return;
    let audio = new Context(), gain = audio.createGain();
    gain.gain.setValueAtTime(0.06, audio.currentTime), gain.gain.exponentialRampToValueAtTime(1e-4, audio.currentTime + 0.35), gain.connect(audio.destination), [660, 880].forEach((frequency, index) => {
      let tone = audio.createOscillator();
      tone.frequency.value = frequency, tone.connect(gain), tone.start(audio.currentTime + index * 0.12), tone.stop(audio.currentTime + index * 0.12 + 0.12);
    }), globalThis.setTimeout(() => {
      audio.close();
    }, 700);
  } catch {
  }
}
function browserDeliveryEnv() {
  return {
    hidden: () => globalThis.document?.visibilityState === "hidden",
    permission: () => globalThis.Notification?.permission ?? "unsupported",
    show(title, options, onClick) {
      try {
        let notification = new globalThis.Notification(title, options);
        notification.onclick = () => {
          globalThis.focus(), notification.close(), onClick();
        };
      } catch {
      }
    },
    beep: chime
  };
}

// raw-css:src/teams/app/create-channel-dialog.css?raw
var create_channel_dialog_default = ":host{font:var(--office-font-size) var(--office-font);color:var(--office-foreground)}dialog{box-sizing:border-box;border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-lg);background:var(--office-popover);width:min(40em,94vw);max-height:90dvh;color:inherit;box-shadow:var(--office-shadow-teams);padding:0}dialog::backdrop{background:var(--office-overlay)}header{justify-content:space-between;align-items:center;gap:var(--office-space-3);padding:var(--office-space-4) var(--office-space-5);border-block-end:var(--office-border-width) solid var(--office-teams-divider);display:flex}h2{font-size:var(--office-font-size-lg);margin:0}form{gap:var(--office-space-3);padding:var(--office-space-5);display:grid}label{gap:var(--office-space-2);font-weight:var(--office-font-weight-bold);display:grid}input,textarea{box-sizing:border-box;width:100%;min-width:0;padding:var(--office-space-3);font:inherit;color:inherit;background:var(--office-field-background);border:var(--office-border-width) solid var(--office-field-border);border-radius:var(--office-radius-md);font-weight:400}textarea{resize:vertical;min-height:6em}p,small{color:var(--office-teams-text-subtle);margin:0;line-height:1.5}.issue{color:var(--office-danger)}footer{justify-content:flex-end;gap:var(--office-space-2);display:flex}button{padding:var(--office-space-2) var(--office-space-4);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);color:inherit;font:inherit;cursor:pointer}button:hover{background:var(--office-selected)}button.primary{background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);border-color:#0000}button.primary:hover{background:var(--office-teams-brand-hover)}:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}";

// src/teams/app/create-channel-dialog.ts
var TeamsCreateChannelDialog = class extends TeamsLitElement {
  static styles = unsafeCSS(withTokens(create_channel_dialog_default));
  static properties = {
    open: { type: Boolean, reflect: true },
    create: { attribute: false },
    name: { state: true },
    description: { state: true },
    issue: { state: true }
  };
  constructor() {
    super(), this.open = false, this.create = void 0, this.name = "", this.description = "", this.issue = void 0;
  }
  willUpdate(changed) {
    changed.has("open") && this.open && (this.name = "", this.description = "", this.issue = void 0);
  }
  updated() {
    let dialog = this.renderRoot.querySelector("dialog");
    this.open && !dialog.open ? dialog.showModal() : !this.open && dialog.open && dialog.close();
  }
  close() {
    this.dispatchEvent(
      new CustomEvent("teams-create-channel-close", { bubbles: true, composed: true })
    );
  }
  submit(event) {
    event.preventDefault();
    let name = sanitizeChannelName(this.name);
    if (!name) {
      this.issue = "enterName", this.renderRoot.querySelector("input")?.focus();
      return;
    }
    this.create?.(name, this.description) || (this.issue = "notCreated");
  }
  render() {
    let nameInvalid = this.issue === "enterName";
    return html`<dialog
			aria-labelledby="title"
			@cancel=${(event) => {
      event.preventDefault(), this.close();
    }}
		>
			<header>
				<h2 id="title">${this.t("channel.create")}</h2>
				<button type="button" aria-label=${this.t("channel.closeCreate")} @click=${this.close}>
					×
				</button>
			</header>
			<form @submit=${this.submit}>
				<label
					>${this.t("channel.name")}<input
						autofocus
						maxlength=${MAX_CHANNEL_NAME_CHARS}
						.value=${this.name}
						@input=${(event) => {
      this.name = event.target.value, this.issue = void 0;
    }}
						placeholder=${this.t("channel.namePlaceholder")}
						aria-invalid=${nameInvalid ? "true" : nothing}
						aria-describedby=${nameInvalid ? "channel-name-help channel-create-error" : "channel-name-help"}
				/></label>
				<small id="channel-name-help"
					>${this.t("channel.maxChars", { count: MAX_CHANNEL_NAME_CHARS })}</small
				>
				<label
					>${this.t("channel.description")}<textarea
						maxlength=${MAX_CHANNEL_TOPIC_CHARS}
						.value=${this.description}
						@input=${(event) => this.description = event.target.value}
						placeholder=${this.t("channel.descriptionPlaceholder")}
					></textarea>
				</label>
				<div>
					<strong>${this.t("channel.standard")}</strong>
					<p>${this.t("channel.standardNote")}</p>
				</div>
				${this.issue ? html`<p id="channel-create-error" class="issue" role="alert">${this.t(`channel.${this.issue}`)}</p>` : nothing}
				<footer>
					<button type="button" @click=${this.close}>${this.t("common.cancel")}</button
					><button type="submit" class="primary">${this.t("common.create")}</button>
				</footer>
			</form>
		</dialog>`;
  }
}, defineTeamsCreateChannelDialog = definer(
  "teams-create-channel-dialog",
  () => TeamsCreateChannelDialog
);

// raw-css:src/teams/app/form-dialog.css?raw
var form_dialog_default = ":host{font:var(--office-font-size) var(--office-font);color:var(--office-foreground)}dialog{box-sizing:border-box;border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-lg);background:var(--office-popover);width:min(40em,94vw);max-height:90dvh;color:inherit;box-shadow:var(--office-shadow-teams);padding:0;overflow:auto}dialog::backdrop{background:var(--office-overlay)}dialog>header{justify-content:space-between;align-items:center;gap:var(--office-space-3);padding:var(--office-space-4) var(--office-space-5);border-block-end:var(--office-border-width) solid var(--office-teams-divider);display:flex}h2{font-size:var(--office-font-size-lg);margin:0}form,.body{gap:var(--office-space-3);padding:var(--office-space-5);display:grid}label,.field{gap:var(--office-space-2);font-weight:var(--office-font-weight-bold);display:grid}input:not([type=checkbox]),textarea,select{box-sizing:border-box;width:100%;min-width:0;padding:var(--office-space-3);font:inherit;color:inherit;background:var(--office-field-background);border:var(--office-border-width) solid var(--office-field-border);border-radius:var(--office-radius-md);font-weight:400}textarea{resize:vertical;min-height:6em}p,small{color:var(--office-teams-text-subtle);margin:0;line-height:1.5}.issue{color:var(--office-danger)}footer{justify-content:flex-end;gap:var(--office-space-2);flex-wrap:wrap;display:flex}button{padding:var(--office-space-2) var(--office-space-4);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);color:inherit;font:inherit;cursor:pointer}button:hover{background:var(--office-selected)}button.primary{background:var(--office-teams-brand);color:var(--office-teams-brand-foreground);border-color:#0000}button.primary:hover{background:var(--office-teams-brand-hover)}button.danger{color:var(--office-danger)}button:disabled{opacity:.5;cursor:default}:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}@media (width<=40em){dialog{border-radius:0;width:100vw;max-width:100vw;height:100dvh;max-height:100dvh}button,input:not([type=checkbox]),select{min-height:2.75em}}";

// src/teams/app/dialog-base.ts
var dialogStyles = (own = "") => withStyles(`${form_dialog_default}
${own}`), TeamsDialog = class extends TeamsElement {
  static properties = {
    open: { type: Boolean, reflect: true }
  };
  constructor() {
    super(), this.open = false;
  }
  updated() {
    let dialog = this.renderRoot.querySelector("dialog");
    dialog && (this.open && !dialog.open ? dialog.showModal() : !this.open && dialog.open && dialog.close());
  }
  requestClose() {
    this.fire("teams-dialog-close", {});
  }
  /** The dialog frame with a title and a close button around `body`. */
  frame(title, body, closeLabel = this.t("common.close")) {
    return html`<dialog
			aria-labelledby="title"
			@cancel=${(event) => {
      event.preventDefault(), this.requestClose();
    }}
		>
			<header>
				<h2 id="title">${title}</h2>
				<button type="button" aria-label=${closeLabel} @click=${this.requestClose}>×</button>
			</header>
			${body}
		</dialog>`;
  }
};

// raw-css:src/teams/app/new-chat-dialog.css?raw
var new_chat_dialog_default = "office-ui-people-picker{font-weight:400}";

// src/teams/app/new-chat-dialog.ts
var TeamsNewChatDialog = class extends TeamsDialog {
  static styles = dialogStyles(new_chat_dialog_default);
  static properties = {
    ...TeamsDialog.properties,
    contacts: { attribute: false },
    create: { attribute: false },
    selected: { state: true },
    name: { state: true },
    issue: { state: true }
  };
  constructor() {
    super(), this.contacts = [], this.create = void 0, this.selected = [], this.name = "", this.issue = "";
  }
  willUpdate(changed) {
    changed.has("open") && this.open && (this.selected = [], this.name = "", this.issue = "");
  }
  submit(event) {
    if (event.preventDefault(), this.selected.length === 0) {
      this.issue = this.t("newChat.pickOne");
      return;
    }
    this.create?.(this.selected, this.selected.length > 1 ? this.name : "") || (this.issue = this.t("newChat.failed"));
  }
  render() {
    let group = this.selected.length > 1;
    return this.frame(
      this.t("chat.new"),
      html`<form @submit=${this.submit}>
				<div class="field">
					${this.t("newChat.to")}
					${this.open ? html`<office-ui-people-picker
									label=${this.t("newChat.peopleLabel")}
									.contacts=${this.contacts}
									.selected=${this.selected}
									@office-people-change=${(e) => {
        this.selected = e.detail.selected.slice(0, MAX_CHAT_MEMBERS - 1), this.issue = "";
      }}
								></office-ui-people-picker>` : nothing}
				</div>
				${group ? html`<label
								>${this.t("chatPeople.groupNameOptional")}<input
									maxlength=${MAX_CHANNEL_NAME_CHARS}
									.value=${this.name}
									placeholder=${this.t("chatPeople.groupPlaceholder")}
									@input=${(e) => this.name = e.target.value}
							/></label>` : nothing}
				<small>${group ? this.t("newChat.hintGroup") : this.t("newChat.hintOne")}</small>
				${this.issue ? html`<p class="issue" role="alert">${this.issue}</p>` : nothing}
				<footer>
					<button type="button" @click=${this.requestClose}>${this.t("common.cancel")}</button>
					<button type="submit" class="primary" ?disabled=${this.selected.length === 0}>
						${this.t(group ? "newChat.startGroup" : "newChat.start")}
					</button>
				</footer>
			</form>`,
      this.t("dialog.closeNewChat")
    );
  }
}, defineTeamsNewChatDialog = definer("teams-new-chat-dialog", () => TeamsNewChatDialog);

// raw-css:src/teams/app/chat-people-dialog.css?raw
var chat_people_dialog_default = "h3{margin:var(--office-space-2) 0 0;font-size:var(--office-font-size)}.rename{align-items:end;gap:var(--office-space-2);grid-template-columns:minmax(0,1fr) auto;padding:0;display:grid}.members{gap:var(--office-space-1);margin:0;padding:0;list-style:none;display:grid}.members li{align-items:center;gap:var(--office-space-3);padding:var(--office-space-1) 0;display:flex}.name{text-overflow:ellipsis;white-space:nowrap;flex:1;min-width:0;overflow:hidden}office-ui-people-picker{font-weight:400}";

// src/teams/app/chat-people-dialog.ts
var TeamsChatPeopleDialog = class extends TeamsDialog {
  static styles = dialogStyles(chat_people_dialog_default);
  static properties = {
    ...TeamsDialog.properties,
    chat: { attribute: false },
    contacts: { attribute: false },
    moderator: { type: Boolean },
    name: { state: true },
    adding: { state: true }
  };
  constructor() {
    super(), this.chat = null, this.contacts = [], this.moderator = false, this.name = "", this.adding = [];
  }
  willUpdate(changed) {
    changed.has("open") && this.open && (this.name = this.chat?.name ?? "", this.adding = []);
  }
  render() {
    let chat = this.chat;
    if (!chat) return this.frame(this.t("chat.people"), html``, this.t("dialog.closePeople"));
    let group = chat.kind === "group";
    return this.frame(
      this.t("chat.people"),
      html`<div class="body">
				${group ? html`<form
								class="rename"
								@submit=${(e) => {
        e.preventDefault(), this.fire("teams-chat-rename", { id: chat.id, name: this.name });
      }}
							>
								<label
									>${this.t("chatPeople.groupName")}<input
										maxlength=${MAX_CHANNEL_NAME_CHARS}
										.value=${this.name}
										placeholder=${this.t("chatPeople.groupPlaceholder")}
										@input=${(e) => this.name = e.target.value}
								/></label>
								<button type="submit">${this.t("chatPeople.rename")}</button>
							</form>` : nothing}
				<h3>${this.t("chatPeople.inChat", { count: chat.members.length })}</h3>
				<ul class="members">
					${chat.members.map(
        (m) => html`<li>
								<office-ui-avatar
									size="sm"
									name=${m.name}
									seed=${m.id}
									presence=${m.availability}
								></office-ui-avatar>
								<span class="name"
									>${m.self ? this.t("common.nameYou", { name: m.name }) : m.name}</span
								>
								${group && !m.self && this.moderator && chat.members.length > 1 ? html`<button
												type="button"
												aria-label=${this.t("people.remove", { name: m.name })}
												@click=${() => this.fire("teams-chat-remove", { id: chat.id, userId: m.id })}
											>
												${this.t("chatPeople.remove")}
											</button>` : nothing}
							</li>`
      )}
				</ul>
				${group ? html`<h3>${this.t("chatPeople.addPeople")}</h3>
								<office-ui-people-picker
									label=${this.t("chatPeople.peopleToAdd")}
									.contacts=${this.contacts}
									.exclude=${chat.members.map((m) => m.id)}
									.selected=${this.adding}
									@office-people-change=${(e) => this.adding = e.detail.selected}
								></office-ui-people-picker>
								<footer>
									<button
										type="button"
										class="primary"
										?disabled=${this.adding.length === 0}
										@click=${() => {
        this.fire("teams-chat-add", { id: chat.id, userIds: this.adding }), this.adding = [];
      }}
									>
										${this.t("chatPeople.addToChat")}
									</button>
								</footer>` : html`<p>${this.t("chatPeople.directNote")}</p>`}
				<footer>
					${chat.canLeave ? html`<button
									type="button"
									class="danger"
									@click=${() => this.fire("teams-chat-leave", { id: chat.id })}
								>
									${this.t("chatPeople.leave")}
								</button>` : nothing}
					<button type="button" @click=${this.requestClose}>${this.t("common.done")}</button>
				</footer>
			</div>`,
      this.t("dialog.closePeople")
    );
  }
}, defineTeamsChatPeopleDialog = definer(
  "teams-chat-people-dialog",
  () => TeamsChatPeopleDialog
);

// raw-css:src/teams/app/meeting-dialog.css?raw
var meeting_dialog_default = ".times{gap:var(--office-space-3);grid-template-columns:repeat(2,minmax(0,1fr));display:grid}office-ui-people-picker{font-weight:400}@media (width<=40em){.times{grid-template-columns:minmax(0,1fr)}}";
var monthDay = (month, day, i18n) => new Intl.DateTimeFormat(i18n.locale, { month: "long", day: "numeric", timeZone: "UTC" }).format(
  Date.UTC(2e3, month - 1, day)
), weekdayName = (weekday, i18n) => new Intl.DateTimeFormat(i18n.locale, { weekday: "long", timeZone: "UTC" }).format(
  Date.UTC(2e3, 0, 2 + weekday % 7)
), ORDINAL_KEYS = {
  1: "repeat.monthlyOrdinal.1",
  2: "repeat.monthlyOrdinal.2",
  3: "repeat.monthlyOrdinal.3",
  4: "repeat.monthlyOrdinal.4",
  [-1]: "repeat.monthlyOrdinal.last"
}, monthlyWeekday = (ordinal, weekday, i18n) => i18n.t(ORDINAL_KEYS[ordinal] ?? "repeat.monthlyOrdinal.1", {
  weekday: weekdayName(weekday, i18n)
}), NO_REPEAT = { repeat: "none", monthlyBy: "date", ordinal: 1 }, repeatValue = (r) => r.repeat === "monthly" ? r.monthlyBy === "weekday" ? `monthly-${r.ordinal}` : "monthly-date" : r.repeat;
function parseRepeatValue(value) {
  if (value === "monthly-date") return { repeat: "monthly", monthlyBy: "date", ordinal: 1 };
  let m = /^monthly-(-?\d)$/u.exec(value);
  return m ? { repeat: "monthly", monthlyBy: "weekday", ordinal: Number(m[1]) } : value === "daily" || value === "weekly" || value === "yearly" ? { repeat: value, monthlyBy: "date", ordinal: 1 } : NO_REPEAT;
}
function repeatOptions(start, zone, i18n = teamsI18n()) {
  let { month, day, weekday, ordinals } = repeatChoices(start, zone);
  return [
    { value: "none", label: i18n.t("repeat.none") },
    { value: "daily", label: i18n.t("repeat.daily") },
    { value: "weekly", label: i18n.t("repeat.weekly") },
    { value: "monthly-date", label: i18n.t("repeat.monthlyDay", { day }) },
    ...ordinals.map((o) => ({
      value: `monthly-${o}`,
      label: monthlyWeekday(o, weekday, i18n)
    })),
    { value: "yearly", label: i18n.t("repeat.yearlyOn", { date: monthDay(month, day, i18n) }) }
  ];
}
var inSentence = (label, i18n) => label.charAt(0).toLocaleLowerCase(i18n.locale) + label.slice(1);
function repeatText(m, i18n = teamsI18n()) {
  if (m.repeat === "none") return "";
  let { month, day, weekday } = repeatChoices(m.start, m.zone), rule = m.repeat === "daily" ? i18n.t("repeat.daily") : m.repeat === "weekly" ? i18n.t("repeat.weekly") : m.repeat === "yearly" ? i18n.t("repeat.yearlyOn", { date: monthDay(month, day, i18n) }) : m.monthlyBy === "weekday" && m.ordinal !== void 0 ? monthlyWeekday(m.ordinal, weekday, i18n) : i18n.t("repeat.monthlyDay", { day });
  return i18n.t("repeat.sentence", { rule: inSentence(rule, i18n) });
}

// src/teams/app/meeting-dialog.ts
var SLOT = 30 * MINUTE_MS;
function localDateTime(instant) {
  return { text: toLocalInput(instant), instant };
}
function editLocalDateTime(current, text) {
  if (text === current.text) return current;
  let instant = new Date(text).getTime();
  return {
    text,
    instant: Number.isFinite(instant) && text.startsWith(toLocalInput(instant)) ? instant : NaN
  };
}
var repeatOption = (o, current) => html`<option value=${o.value} ?selected=${o.value === current}>${o.label}</option>`;
function repeatFields(r) {
  return r.repeat !== "monthly" ? { repeat: r.repeat } : r.monthlyBy === "weekday" ? { repeat: "monthly", monthlyBy: "weekday", ordinal: r.ordinal } : { repeat: "monthly", monthlyBy: "date" };
}
function toLocalInput(ms) {
  let d = new Date(ms), p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}`;
}
var TeamsMeetingDialog = class extends TeamsDialog {
  static styles = dialogStyles(meeting_dialog_default);
  static properties = {
    ...TeamsDialog.properties,
    meeting: { attribute: false },
    start: { type: Number },
    occurrence: { type: Number },
    contacts: { attribute: false },
    channels: { attribute: false },
    save: { attribute: false },
    meetingTitle: { state: true },
    description: { state: true },
    startTime: { state: true },
    endTime: { state: true },
    repeatChoice: { state: true },
    endMode: { state: true },
    untilText: { state: true },
    countText: { state: true },
    channelId: { state: true },
    attendees: { state: true },
    issue: { state: true }
  };
  constructor() {
    super(), this.meeting = null, this.start = 0, this.occurrence = 0, this.contacts = [], this.channels = [], this.save = void 0, this.meetingTitle = "", this.description = "", this.startTime = { text: "", instant: NaN }, this.endTime = { text: "", instant: NaN }, this.repeatChoice = NO_REPEAT, this.endMode = "never", this.untilText = "", this.countText = "10", this.channelId = "", this.attendees = [], this.issue = "";
  }
  willUpdate(changed) {
    if (!changed.has("open") || !this.open) return;
    let m = this.meeting, one = m && this.occurrence ? occurrenceAt(m, this.start || m.start, this.occurrence) : null, begin = one?.start ?? m?.start ?? (this.start || Math.ceil(Date.now() / SLOT) * SLOT);
    this.meetingTitle = one?.title ?? m?.title ?? "", this.description = one?.description ?? m?.description ?? "", this.startTime = localDateTime(begin), this.endTime = localDateTime(one?.end ?? m?.end ?? begin + SLOT), this.repeatChoice = m ? { repeat: m.repeat, monthlyBy: m.monthlyBy ?? "date", ordinal: m.ordinal ?? 1 } : NO_REPEAT, this.endMode = m?.count !== void 0 ? "count" : m?.until !== void 0 ? "date" : "never", this.countText = String(m?.count ?? 10), this.untilText = toLocalInput(m?.until ?? begin + 28 * 864e5).slice(0, 10), this.channelId = m?.channelId ?? "", this.attendees = m?.attendees.map((a) => a.id) ?? [], this.issue = "";
  }
  moveStart(value) {
    let before = this.startTime.instant;
    this.startTime = editLocalDateTime(this.startTime, value);
    let after = this.startTime.instant, end = this.endTime.instant;
    Number.isFinite(before) && Number.isFinite(after) && Number.isFinite(end) && (this.endTime = localDateTime(end + (after - before))), this.issue = "";
  }
  /** The zone the series is defined in: the organizer's for an existing meeting, else this device's. */
  zone() {
    return this.meeting?.zone ?? localZone();
  }
  /**
   * The repeat to store. A weekday ordinal that no longer fits the start date (the start moved)
   * becomes the first one that does.
   */
  repeatToStore(start) {
    let choice = this.repeatChoice;
    if (!Number.isFinite(start) || choice.repeat !== "monthly" || choice.monthlyBy !== "weekday")
      return choice;
    let fits = repeatOptions(start, this.zone(), this.i18n).map((o) => o.value);
    return fits.includes(repeatValue(choice)) ? choice : parseRepeatValue(fits.find((v) => v.startsWith("monthly-") && v !== "monthly-date") ?? "");
  }
  validCount() {
    let n = Number(this.countText);
    return Number.isInteger(n) && n >= 1 && n <= MAX_RECURRENCE_COUNT;
  }
  untilTime() {
    return (/* @__PURE__ */ new Date(`${this.untilText}T23:59:59.999`)).getTime();
  }
  validUntil(start) {
    let until = this.untilTime();
    return Number.isFinite(until) && until >= start;
  }
  /** The end of the repeat to store: a count, the end of a day, or none (null clears an old end). */
  recurrenceEnd() {
    return this.repeatChoice.repeat === "none" || this.endMode === "never" ? { count: null, until: null } : this.endMode === "count" ? { count: Number(this.countText), until: null } : { count: null, until: this.untilTime() };
  }
  submit(event) {
    event.preventDefault();
    let start = this.startTime.instant, end = this.endTime.instant;
    if (!this.meetingTitle.trim()) this.issue = this.t("meeting.addTitle");
    else if (this.startTime.text && !Number.isFinite(start) || this.endTime.text && !Number.isFinite(end))
      this.issue = this.t("meeting.skippedTime");
    else if (!Number.isFinite(start) || !Number.isFinite(end))
      this.issue = this.t("meeting.pickStartEnd");
    else if (end <= start) this.issue = this.t("meeting.endAfterStart");
    else if (end - start > 1440 * MINUTE_MS) this.issue = this.t("meeting.maxDuration");
    else if (this.occurrence) {
      let one = { title: this.meetingTitle, description: this.description, start, end };
      this.save?.(one, this.meeting?.id, this.occurrence) || (this.issue = this.t("meeting.notSaved"));
    } else this.repeatChoice.repeat !== "none" && this.endMode === "count" && !this.validCount() ? this.issue = this.t("meeting.countRange", { max: MAX_RECURRENCE_COUNT }) : this.repeatChoice.repeat !== "none" && this.endMode === "date" && !this.validUntil(start) ? this.issue = this.t("meeting.untilBeforeStart") : this.save?.(
      {
        title: this.meetingTitle,
        description: this.description,
        start,
        end,
        ...repeatFields(this.repeatToStore(start)),
        ...this.recurrenceEnd(),
        attendeeIds: this.channelId ? [] : this.attendees,
        ...this.channelId ? { channelId: this.channelId } : {}
      },
      this.meeting?.id
    ) || (this.issue = this.t("meeting.notSaved"));
  }
  render() {
    let editing = this.meeting !== null, single = this.occurrence !== 0, current = repeatValue(this.repeatToStore(this.startTime.instant));
    return this.frame(
      this.t(single ? "meeting.editEvent" : editing ? "meeting.edit" : "calendar.newMeeting"),
      html`<form @submit=${this.submit}>
				<label
					>${this.t("meeting.title")}<input
						maxlength=${MAX_MEETING_TITLE}
						.value=${this.meetingTitle}
						placeholder=${this.t("meeting.titlePlaceholder")}
						@input=${(e) => {
        this.meetingTitle = e.target.value, this.issue = "";
      }}
				/></label>
				<div class="times">
					<label
						>${this.t("meeting.start")}<input
							type="datetime-local"
							.value=${this.startTime.text}
							@change=${(e) => this.moveStart(e.target.value)}
					/></label>
					<label
						>${this.t("meeting.end")}<input
							type="datetime-local"
							.value=${this.endTime.text}
							@change=${(e) => {
        this.endTime = editLocalDateTime(
          this.endTime,
          e.target.value
        ), this.issue = "";
      }}
					/></label>
				</div>
				${single ? html`<small>${this.t("meeting.onlyThisEvent")}</small>` : html`
								<label
									>${this.t("meeting.repeat")}<select
										@change=${(e) => this.repeatChoice = parseRepeatValue(e.target.value)}
									>
										${repeatOptions(
        this.startTime.instant || Date.now(),
        this.zone(),
        this.i18n
      ).map((o) => repeatOption(o, current))}
									</select></label
								>
								${this.repeatChoice.repeat === "none" ? nothing : html`<label
													>${this.t("meeting.ends")}<select
														.value=${this.endMode}
														@change=${(e) => this.endMode = e.target.value}
													>
														<option value="never">${this.t("meeting.endsNever")}</option>
														<option value="date">${this.t("meeting.endsDate")}</option>
														<option value="count">${this.t("meeting.endsCount")}</option>
													</select></label
												>
												${this.endMode === "date" ? html`<label
																>${this.t("meeting.endDate")}<input
																	type="date"
																	.value=${this.untilText}
																	@change=${(e) => {
        this.untilText = e.target.value, this.issue = "";
      }}
															/></label>` : nothing}
												${this.endMode === "count" ? html`<label
																>${this.t("meeting.numberOfEvents")}<input
																	type="number"
																	min="1"
																	max=${MAX_RECURRENCE_COUNT}
																	.value=${this.countText}
																	@input=${(e) => {
        this.countText = e.target.value, this.issue = "";
      }}
															/></label>` : nothing}`}
								<label
									>${this.t("meeting.channelOptional")}<select
										?disabled=${editing}
										.value=${this.channelId}
										@change=${(e) => this.channelId = e.target.value}
									>
										<option value="">${this.t("meeting.noChannel")}</option>
										${this.channels.map((c) => html`<option value=${c.id}># ${c.name}</option>`)}
									</select></label
								>
								${this.channelId ? html`<small>${this.t("meeting.channelNote")}</small>` : html`<div class="field">
												${this.t("meeting.attendees")}
												<office-ui-people-picker
													label=${this.t("meeting.attendees")}
													.contacts=${this.contacts}
													.selected=${this.attendees}
													@office-people-change=${(e) => this.attendees = e.detail.selected}
												></office-ui-people-picker>
											</div>`}
							`}
				<label
					>${this.t("meeting.detailsOptional")}<textarea
						maxlength=${MAX_MEETING_DESCRIPTION}
						.value=${this.description}
						placeholder=${this.t("meeting.detailsPlaceholder")}
						@input=${(e) => this.description = e.target.value}
					></textarea>
				</label>
				<small>${this.t("meeting.zoneNote")}</small>
				${this.issue ? html`<p class="issue" role="alert">${this.issue}</p>` : nothing}
				<footer>
					<button type="button" @click=${this.requestClose}>${this.t("common.cancel")}</button>
					<button type="submit" class="primary">
						${this.t(editing ? "common.save" : "meeting.send")}
					</button>
				</footer>
			</form>`,
      this.t(
        single ? "dialog.closeEditEvent" : editing ? "dialog.closeEditMeeting" : "dialog.closeNewMeeting"
      )
    );
  }
}, defineTeamsMeetingDialog = definer("teams-meeting-dialog", () => TeamsMeetingDialog);

// raw-css:src/teams/app/meeting-details.css?raw
var meeting_details_default = ".when{align-items:center;gap:var(--office-space-2);color:var(--office-foreground);font-weight:var(--office-font-weight-bold);display:flex}h3{margin:0 0 var(--office-space-1);font-size:var(--office-font-size)}.people ul{margin:0;padding-inline-start:var(--office-space-5)}.description{color:var(--office-foreground);white-space:pre-wrap}.scope{gap:var(--office-space-3);display:grid}.scope fieldset{gap:var(--office-space-2);padding:var(--office-space-3);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);margin:0;display:grid}.scope label{align-items:center;gap:var(--office-space-2);display:flex}footer[hidden]{display:none}";

// src/teams/app/meeting-details.ts
var TeamsMeetingDetails = class extends TeamsDialog {
  static styles = dialogStyles(meeting_details_default);
  static properties = {
    ...TeamsDialog.properties,
    meeting: { attribute: false },
    occurrenceStart: { type: Number },
    occurrenceId: { type: Number },
    zone: { type: String },
    channelName: { type: String },
    pending: { state: true },
    scope: { state: true },
    icsFailed: { state: true }
  };
  constructor() {
    super(), this.meeting = null, this.occurrenceStart = 0, this.zone = "", this.channelName = "", this.pending = null, this.scope = "occurrence";
  }
  willUpdate(changed) {
    (changed.has("open") || changed.has("meeting") || changed.has("occurrenceStart") || changed.has("occurrenceId")) && (this.pending = null, this.icsFailed = false);
  }
  exportIcs() {
    this.meeting && (this.icsFailed = !this.fire("teams-meeting-ics", { meetingId: this.meeting.id }, true));
  }
  emit(name) {
    this.meeting && this.fire(name, { meetingId: this.meeting.id });
  }
  /** Edit or cancel: a repeating meeting asks which events first. */
  async change(action) {
    if (this.meeting?.repeat === "none") {
      this.finish(action, "series");
      return;
    }
    this.pending = action, this.scope = "occurrence", await this.updateComplete, this.open && this.pending === action && this.renderRoot.querySelector('input[name="scope"]:checked')?.focus();
  }
  async backFromScope() {
    let action = this.pending;
    action && (this.pending = null, await this.updateComplete, this.open && this.pending === null && this.renderRoot.querySelector(`[data-scope-action="${action}"]`)?.focus());
  }
  finish(action, scope) {
    this.meeting && (this.fire(`teams-meeting-${action}`, {
      meetingId: this.meeting.id,
      scope,
      recurrenceId: this.occurrenceId ?? occurrenceAt(this.meeting, this.occurrenceStart || this.meeting.start)?.recurrenceId ?? this.meeting.start
    }), this.pending = null);
  }
  endText(m) {
    let date = (ms) => new Intl.DateTimeFormat(this.i18n.intl, {
      dateStyle: "medium",
      ...this.zone ? { timeZone: this.zone } : {}
    }).format(ms);
    return m.count !== void 0 ? this.tn("details.times", m.count) : m.until !== void 0 ? this.t("details.until", { date: date(m.until) }) : "";
  }
  scopeChoice(action) {
    let options = [
      ["occurrence", this.t(action === "edit" ? "details.thisEvent" : "details.thisEventOnly")],
      ["series", this.t("details.allEvents")]
    ];
    return html`<form
			class="scope"
			@submit=${(e) => {
      e.preventDefault(), this.finish(action, this.scope);
    }}
		>
			<fieldset>
				<legend>
					${this.t(action === "edit" ? "details.editRecurring" : "details.cancelRecurring")}
				</legend>
				${options.map(
      ([value, label]) => html`<label
							><input
								type="radio"
								name="scope"
								.value=${value}
								.checked=${this.scope === value}
								@change=${() => this.scope = value}
							/>
							${label}</label
						>`
    )}
			</fieldset>
			<footer>
				<button type="button" @click=${this.backFromScope}>${this.t("common.back")}</button>
				<button type="submit" class=${action === "cancel" ? "danger" : "primary"}>
					${this.t(action === "edit" ? "details.continue" : "details.cancelMeeting")}
				</button>
			</footer>
		</form>`;
  }
  render() {
    let m = this.meeting;
    if (!m)
      return this.frame(this.t("details.meeting"), html``, this.t("dialog.closeMeetingDetails"));
    let occurrence = occurrenceAt(m, this.occurrenceStart || m.start, this.occurrenceId), start = occurrence?.start ?? (this.occurrenceStart || m.start), end = occurrence?.end ?? start + (m.end - m.start), description = occurrence?.description ?? m.description, hasChat = !!(m.chatId ?? m.channelId);
    return this.frame(
      occurrence?.title ?? m.title,
      html`<div class="body">
				<p class="when">
					${icon("calendar")} ${formatWhen(start, end, this.locale, this.zone || void 0)}
				</p>
				${m.repeat !== "none" ? html`<p>${repeatText(m, this.i18n)}${this.endText(m)}</p>` : nothing}
				${m.zone !== this.zone ? html`<p>${this.t("details.organizerZone", { zone: m.zone.replaceAll("_", " ") })}</p>` : nothing}
				<p>
					${m.mine ? this.t("details.organizedByYou") : this.t("details.organizedBy", { name: m.organizerName })}
				</p>
				${m.channelId ? html`<p>
								${this.t("details.channelMeeting", { channel: this.channelName || this.t("details.aChannel") })}
							</p>` : html`<div class="people">
								<h3>${this.t("details.attendees", { count: m.attendees.length + 1 })}</h3>
								<ul>
									<li>${this.t("details.organizerItem", { name: m.organizerName })}</li>
									${m.attendees.map((a) => html`<li>${a.name}</li>`)}
								</ul>
							</div>`}
				${description ? html`<p class="description">${description}</p>` : nothing}
				${this.pending ? this.scopeChoice(this.pending) : nothing}
				${this.icsFailed ? html`<p class="issue" role="alert">${this.t("app.downloadFailed")}</p>` : nothing}
				<footer ?hidden=${this.pending !== null}>
					<button type="button" class="primary" @click=${() => this.emit("teams-meeting-join")}>
						${this.t(m.live ? "call.joinNow" : "call.join")}
					</button>
					${hasChat ? html`<button type="button" @click=${() => this.emit("teams-meeting-chat")}>
									${this.t("details.meetingChat")}
								</button>` : nothing}
					<button type="button" @click=${this.exportIcs}>${this.t("details.exportIcs")}</button>
					${m.mine ? html`<button
										type="button"
										data-scope-action="edit"
										@click=${() => {
        this.change("edit");
      }}
									>
										${this.t("common.edit")}
									</button>
									<button
										type="button"
										class="danger"
										data-scope-action="cancel"
										@click=${() => {
        this.change("cancel");
      }}
									>
										${this.t("details.cancelMeeting")}
									</button>` : nothing}
				</footer>
			</div>`,
      this.t("dialog.closeMeetingDetails")
    );
  }
}, defineTeamsMeetingDetails = definer(
  "teams-meeting-details",
  () => TeamsMeetingDetails
);
var PRESENCE_KEY2 = {
  available: "presence.available",
  busy: "presence.busy",
  dnd: "presence.dnd",
  brb: "presence.brb",
  away: "presence.away",
  offline: "presence.offline"
};
function chatHeader(chat, on, i18n = teamsI18n()) {
  let { t } = i18n, other = chat.kind === "direct" ? chat.members.find((m) => !m.self) : void 0, online = chat.members.filter((m) => !m.self && m.availability !== "offline").length, topic = chat.kind === "direct" ? other ? t(other.activity === "meeting" ? "presence.inMeeting" : PRESENCE_KEY2[other.availability]) : "" : online ? t("chat.peopleOnline", { count: chat.members.length, online }) : i18n.tn("chat.peopleCount", chat.members.length);
  return html`<header class="channel-head chat-head">
		<button
			type="button"
			class="back"
			aria-label=${t("chat.backToChats")}
			title=${t("chat.backToChats")}
			@click=${on.back}
		>
			${icon("back")}
		</button>
		${other ? html`<office-ui-avatar
						name=${other.name}
						seed=${other.id}
						presence=${other.availability}
					></office-ui-avatar>` : html`<span class="group-mark" aria-hidden="true"
						>${icon(chat.meetingId ? "calendar" : "users")}</span
					>`}
		<h1>${chat.title}</h1>
		<span class="topic">${topic}</span>
		<div class="people" aria-label=${t("chat.peopleInChat")}>
			${chat.members.slice(0, 5).map(
    (m) => html`<office-ui-avatar
							size="sm"
							name=${m.name}
							seed=${m.id}
							presence=${m.availability}
						></office-ui-avatar>`
  )}
			${chat.members.length > 5 ? html`<span class="more">+${chat.members.length - 5}</span>` : nothing}
		</div>
		<button type="button" class="chat-people" @click=${on.people}>
			${icon("users")} ${t("chat.people")}
		</button>
		<button type="button" class="meet" @click=${on.call}>
			${t(chat.live ? "call.joinCall" : "chat.call")}
		</button>
	</header>`;
}
function meetingCards(meetings, now) {
  let out = {};
  for (let m of meetings) {
    let next = occurrencesBetween(m, now, now + 3456e7)[0];
    out[m.id] = {
      title: m.title,
      start: next?.start ?? m.start,
      end: next?.end ?? m.end,
      live: m.live
    };
  }
  return out;
}

// src/teams/app/calendar-app.ts
function downloadIcs(name, text) {
  let doc = globalThis.document;
  if (!doc || typeof URL.createObjectURL != "function") return false;
  let link = doc.createElement("a");
  try {
    let url = URL.createObjectURL(new Blob([text], { type: "text/calendar;charset=utf-8" }));
    try {
      link.href = url, link.download = name, doc.body.append(link), link.click();
    } finally {
      link.remove(), setTimeout(() => URL.revokeObjectURL(url), 1e3);
    }
    return !0;
  } catch {
    return false;
  }
}

// src/teams/app/teams-app.ts
var LOCAL_THEME = THEME_CSS.replaceAll(
  ':root[data-office-theme="dark"]',
  ':host([data-office-theme="dark"])'
).replaceAll(':root:not([data-office-theme="light"])', ':host([data-office-theme="system"])').replaceAll(":root", ":host([data-office-theme])"), RAIL = [
  { id: "activity", label: "rail.activity", icon: "bell" },
  { id: "chat", label: "rail.chat", icon: "message" },
  { id: "teams", label: "rail.teams", icon: "users" },
  { id: "calendar", label: "rail.calendar", icon: "calendar" },
  { id: "calls", label: "rail.calls", icon: "phone", secondary: true },
  { id: "files", label: "rail.files", icon: "folder", secondary: true },
  {
    id: "followed",
    label: "rail.followed",
    shortLabel: "rail.threads",
    icon: "chat",
    secondary: true
  },
  { id: "drafts", label: "rail.drafts", icon: "chat", secondary: true }
], knownTheme = (theme) => theme === "dark" || theme === "light" ? theme : "system", TeamsApp = class extends TeamsLitElement {
  static styles = [unsafeCSS(LOCAL_THEME), unsafeCSS(withTokens(teams_app_default))];
  static properties = {
    workspaceId: { type: String, attribute: "workspace-id" },
    userName: { type: String, attribute: "user-name" },
    userId: { type: String, attribute: "user-id" },
    serverConfig: { type: String, attribute: "server-config" },
    config: { attribute: false },
    uploadFile: { attribute: false },
    openers: { attribute: false },
    embeds: { attribute: false },
    preview: { state: true },
    addingTab: { state: true },
    creatingChannel: { state: true },
    newChat: { state: true },
    chatPeople: { state: true },
    meetingForm: { state: true },
    meetingDetails: { state: true },
    rail: { state: true },
    tab: { state: true },
    focusedChannelTab: { state: true },
    panel: { state: true },
    meeting: { state: true },
    settingsOpen: { state: true },
    mobileView: { state: true },
    toast: { state: true },
    activityToasts: { state: true },
    activityFilter: { state: true },
    highlightId: { state: true },
    identity: { state: true },
    followedUnreadOnly: { state: true },
    theme: { state: true },
    fileOpenPreference: { state: true },
    chatDensity: { state: true },
    showAppNames: { state: true },
    authRevision: { state: true }
  };
  /** Sign-in for servers that require accounts; a server without them never gates the app. */
  signIn = new SignInFlow({
    changed: () => this.authRevision++,
    emit: (name, detail) => this.dispatchEvent(new CustomEvent(name, { detail, bubbles: true, composed: true })),
    i18n: () => this.i18n
  });
  authKey = "";
  teams = new TeamsController(
    this,
    (text) => this.notify(localizeCoreText(text, this.i18n)),
    (item) => this.announce(item),
    () => this.i18n
  );
  /** `disconnect()` was called: no client runs until `connect()`. */
  offline = false;
  toastTimer;
  activityToastTimers = /* @__PURE__ */ new Map();
  highlightTimer;
  stopActivity;
  openRequest = 0;
  /** The channel last open in the Teams app, restored when you come back from Chat. */
  lastChannelId = "";
  retainedTab;
  themeStorageKey = "";
  popoutRequested = new URL(globalThis.location?.href ?? "https://workspace.invalid").searchParams.get(
    "openteams-file"
  ) === "1";
  popout = filePopoutDetail(
    globalThis.location?.href ?? "https://workspace.invalid"
  );
  constructor() {
    super(), this.workspaceId = "demo", this.userName = "", this.userId = "", this.serverConfig = "", this.config = null, this.uploadFile = void 0, this.openers = {}, this.embeds = {}, this.preview = null, this.retainedTab = void 0, this.addingTab = false, this.creatingChannel = false, this.newChat = false, this.chatPeople = false, this.meetingForm = null, this.meetingDetails = null, this.rail = "teams", this.tab = "posts", this.focusedChannelTab = null, this.panel = "", this.meeting = false, this.settingsOpen = false, this.mobileView = "conversation", this.toast = "", this.activityToasts = [], this.activityFilter = "all", this.highlightId = "", this.identity = null, this.followedUnreadOnly = false, this.theme = "system", this.fileOpenPreference = "teams", this.chatDensity = "comfy", this.showAppNames = true, this.authRevision = 0, this.teams.subscribe(
      lifecycleListener(
        () => ({ client: this.teams.client, state: this.teams.state }),
        (name, detail) => this.dispatchEvent(new CustomEvent(name, { detail, bubbles: true, composed: true }))
      )
    );
  }
  /** The core client behind this element, for hosts that want the raw actions. */
  get client() {
    return this.teams.client;
  }
  // ---- host API (the framework bindings' handle) -------------------------------------------
  /** The state the element shows, or `null` while no client runs. */
  getState() {
    return this.teams.state;
  }
  /**
   * Calls `listener` after every state change and whenever the client is replaced or stopped, for
   * the life of the element: one subscription follows every client it creates.
   */
  subscribeState(listener) {
    return this.teams.subscribe(listener);
  }
  /** Starts the client again (after `disconnect()`, or to reconnect now). */
  connect() {
    this.offline = false, this.teams.stop(), this.requestUpdate();
  }
  /** Stops the client and keeps it stopped until `connect()`; the workspace stays on screen. */
  disconnect() {
    this.offline = true, this.teams.stop(), this.requestUpdate();
  }
  /** Opens a channel or chat as if it was clicked. `false` when an unsaved preview kept it. */
  openChannel(channelId) {
    return this.selectChannel(channelId);
  }
  /** Opens the call (pre-join first) of a channel or chat; default the selected one. */
  startCall(channelId) {
    this.startMeeting(channelId);
  }
  /** Moves the keyboard to the message box, or to the app bar when there is none. */
  focusWorkspace() {
    let input = this.renderRoot.querySelector("main office-ui-chat-composer:not([disabled])")?.shadowRoot?.querySelector("textarea:not(:disabled)");
    if (input)
      return input.focus({ preventScroll: true }), true;
    let rail = this.renderRoot.querySelector("office-ui-app-rail");
    return rail?.focus(), !!rail;
  }
  connectedCallback() {
    installOfficeUiTheme(), defineMenuItem(), defineMenuButton(), defineSwitch(), defineMessageDialog(), definePresence(), registerTeams(), defineTeamsSettings(), defineTeamsContentPreview(), defineTeamsChannelTab(), defineTeamsFilesPanel(), defineTeamsProfileMenu(), defineTeamsPinnedBar(), defineTeamsCreateChannelDialog(), defineTeamsNewChatDialog(), defineTeamsChatPeopleDialog(), defineTeamsMeetingDialog(), defineTeamsMeetingDetails(), defineTeamsSignIn(), this.stopActivity = watchActivity(this.ownerDocument, () => this.teams.client?.noteActivity()), super.connectedCallback(), this.signIn.phase === "checking" && this.authRevision++;
  }
  // ---- lifecycle --------------------------------------------------------------------------
  resolveConfig() {
    if (this.config) return this.config;
    if (this.serverConfig)
      try {
        return parseServerConfig(JSON.parse(this.serverConfig)).config;
      } catch {
      }
    return loadConfig() ?? parseServerConfig({}).config;
  }
  willUpdate(changed) {
    if (changed.has("addingTab") && this.addingTab && this.loadAddTabDialog(), this.popoutRequested) return;
    if (this.offline) return this.teams.stop();
    let base = this.resolveConfig(), waiting = this.signIn.gate(base), authKey = `${waiting}|${this.signIn.session?.token ?? ""}`, restart = ["workspaceId", "userName", "userId", "serverConfig", "config", "identity"].some(
      (k) => changed.has(k)
    ) || changed.has("authRevision") && authKey !== this.authKey;
    if (this.authKey = authKey, !restart && this.teams.client) return;
    if (this.preview = null, this.tab = "posts", this.addingTab = false, this.creatingChannel = false, this.newChat = this.chatPeople = false, this.meetingForm = this.meetingDetails = null, this.settingsOpen = false, this.openRequest++, waiting) return this.teams.stop();
    let account = this.signIn.session, remembered = this.identity ?? loadIdentity(), named = account ? {
      id: account.userId,
      name: this.userName || (remembered?.id === account.userId ? remembered.name : account.userId)
    } : this.userName ? { id: this.userId || loadIdentity()?.id || crypto.randomUUID(), name: this.userName } : remembered;
    if (this.userName && !this.userId && !account && saveIdentity(named), !named) return this.teams.stop();
    let workspaceId = isWorkspaceId(this.workspaceId) ? this.workspaceId : "demo";
    this.themeStorageKey = `teams:theme:${encodeURIComponent(workspaceId)}:${encodeURIComponent(named.id)}`, this.hasAttribute("host-theme") || (this.theme = knownTheme(this.savedTheme())), this.applyTheme(), this.showAppNames = safeStorage.getItem(this.themeStorageKey.replace("teams:theme:", "teams:app-names:")) !== "false", this.chatDensity = safeStorage.getItem(this.themeStorageKey.replace("teams:theme:", "teams:density:")) === "compact" ? "compact" : "comfy", this.fileOpenPreference = safeStorage.getItem(this.themeStorageKey.replace("teams:theme:", "teams:file-open:")) === "browser" ? "browser" : "teams";
    try {
      this.teams.start({
        workspaceId,
        user: named,
        config: this.signIn.apply(base),
        moderator: account?.role === "moderator",
        storage: safeStorage,
        ...this.uploadFile ? { uploadFile: this.uploadFile } : {}
      });
    } catch (cause) {
      this.teams.stop();
      let error = cause instanceof Error ? cause : new Error(String(cause));
      this.dispatchEvent(
        new CustomEvent("teams-error", {
          detail: { kind: "start", error },
          bubbles: true,
          composed: true
        })
      );
      return;
    }
    this.dispatchEvent(
      new CustomEvent("teams-ready", { detail: { user: named }, bubbles: true, composed: true })
    );
  }
  updated() {
    this.setAttribute("data-chat-density", this.chatDensity);
    let state = this.teams.state;
    this.signIn.watchConnection(state?.status === "connected", this.resolveConfig()), state?.channels.some((c) => c.id === state.selectedChannelId) && (this.lastChannelId = state.selectedChannelId), state?.thread && document.visibilityState === "visible" && this.renderRoot.querySelector(".thread-pane") && this.teams.client?.markThreadRead(state.selectedChannelId, state.thread.root.id);
  }
  /** Add a Tab is opened rarely, so its dialog loads then; the element upgrades in place, open. */
  async loadAddTabDialog() {
    try {
      (await import('./add-tab-dialog-RN25SEXO.js')).defineTeamsAddTabDialog();
    } catch {
      this.addingTab = false, this.notify(this.t("tab.openFailed"));
    }
  }
  notify(text) {
    this.toast = text, clearTimeout(this.toastTimer), this.toastTimer = setTimeout(() => this.toast = "", 4e3);
  }
  /** Deliver a notification the core allowed: a toast in a visible tab, else a desktop one. */
  announce(item) {
    let settings = this.teams.client?.getState().notificationSettings;
    settings && deliverNotification(item, settings, browserDeliveryEnv(), {
      toast: (entry) => {
        this.activityToasts = [
          entry,
          ...this.activityToasts.filter((t) => t.id !== entry.id)
        ].slice(0, 3), clearTimeout(this.activityToastTimers.get(entry.id)), this.activityToastTimers.set(
          entry.id,
          setTimeout(() => this.dismissToast(entry.id), 6e3)
        );
      },
      open: (entry) => entry.kind === "meeting" ? this.openMeeting(entry.messageId) : void this.openActivity(entry.id)
    });
  }
  // ---- intent -> client actions -----------------------------------------------------------
  async openFile(a, mode) {
    if (!this.canLeaveContent(() => {
      this.openFile(a, mode);
    })) return;
    let browser = mode === "browser" || !mode && a.kind !== "other" && a.kind !== "vsdx" && this.fileOpenPreference === "browser", popout = browser ? globalThis.open("about:blank", "_blank") : null;
    popout && (popout.opener = null);
    let request = ++this.openRequest, channelId = a.channelId ?? this.teams.state?.selectedChannelId, url = await this.teams.client?.fileUrl(a);
    if (request !== this.openRequest || !this.isConnected) {
      popout?.close();
      return;
    }
    if (!this.canLeaveContent(() => {
      this.openFile(a, mode);
    })) {
      popout?.close();
      return;
    }
    let detail = { attachment: a, url, ...channelId ? { channelId } : {} };
    if (!this.dispatchEvent(
      new CustomEvent("teams-open-file", {
        detail,
        bubbles: true,
        composed: true,
        cancelable: true
      })
    )) {
      popout?.close();
      return;
    }
    let opener = this.openers[a.kind];
    if (opener)
      return popout?.close(), opener(detail);
    if (browser && url) {
      let target = filePopoutUrl(detail, this.ownerDocument.location.href);
      if (popout && target) {
        popout.location.replace(target);
        return;
      }
      popout?.close(), this.notify(this.t("app.allowPopups"));
      return;
    }
    popout?.close(), url ? this.preview = detail : this.notify(this.t("app.nameOnly"));
  }
  /** Preview a host-provided website or file without changing shared conversation state. */
  previewContent(detail) {
    this.canLeaveContent(() => this.previewContent(detail)) && (this.openRequest++, this.preview = detail);
  }
  /** Context for the in-app confirm and prompt dialogs; they mount inside the app's theme. */
  get dialogs() {
    return { t: (key, params) => this.t(key, params), host: this };
  }
  canLeaveContent(retry) {
    let direct = this.shadowRoot?.querySelector("teams-content-preview"), nested = this.shadowRoot?.querySelector("teams-channel-tab")?.shadowRoot?.querySelector(
      "teams-content-preview"
    );
    return (direct ?? nested)?.canLeave(retry) ?? true;
  }
  /**
   * Close the content preview. When it holds unsaved edits the user is asked in a dialog and this
   * returns false; if they discard, `retry` (the navigation that was held back) runs.
   */
  closePreview(retry) {
    return this.canLeaveContent(retry) ? (this.openRequest++, this.preview = null, true) : false;
  }
  async closeMainPreview() {
    let attachment = this.preview?.attachment;
    if (!this.closePreview(() => {
      this.closeMainPreview();
    }) || !attachment || !("messageId" in attachment) || typeof attachment.messageId != "string")
      return;
    let request = this.openRequest;
    await this.updateComplete, !(!this.isConnected || request !== this.openRequest) && await this.shadowRoot?.querySelector("teams-files-panel")?.focusFile(attachment.messageId, attachment.name, attachment.url);
  }
  disconnectedCallback() {
    this.openRequest++, this.preview = null, clearTimeout(this.toastTimer);
    for (let timer of this.activityToastTimers.values()) clearTimeout(timer);
    this.activityToastTimers.clear(), clearTimeout(this.highlightTimer), this.stopActivity?.(), this.stopActivity = void 0, this.signIn.dispose(), super.disconnectedCallback();
  }
  createChannel() {
    this.teams.state && this.isLocked(this.teams.state) || (this.creatingChannel = true);
  }
  commitChannel(name, description, client) {
    return !this.creatingChannel || !client || client !== this.client || !this.closePreview() ? false : (client.createChannel(name, description), this.creatingChannel = false, this.tab = "posts", this.rail = "teams", this.meeting = false, this.mobileView = "conversation", this.focusChannelHeading(), true);
  }
  async focusChannelHeading() {
    await this.updateComplete, await this.renderRoot.querySelector("teams-create-channel-dialog")?.updateComplete;
    let heading = this.renderRoot.querySelector("main h1");
    heading && !this.creatingChannel && (heading.tabIndex = -1, heading.focus());
  }
  onCallAction(action) {
    let c = this.teams.client;
    c && (action === "chat" || action === "people" ? this.panel = this.panel === action ? "" : action : action === "leave" ? (this.meeting = false, this.panel = "", c.leaveCall()) : action === "mic" ? c.toggleMic() : action === "camera" ? c.toggleCamera() : action === "screen" ? c.toggleScreenShare() : action === "hand" && c.toggleHand());
  }
  applySettings(config) {
    this.closePreview(() => this.applySettings(config)) && (saveConfig(config), this.config = config, this.settingsOpen = false, this.dispatchEvent(
      new CustomEvent("teams-config-change", {
        detail: { config },
        bubbles: true,
        composed: true
      })
    ));
  }
  selectRail(id) {
    this.closePreview(() => this.selectRail(id)) && (this.settingsOpen = false, id === "teams" && this.leaveChatSelection(), this.rail = id, this.meeting = false, this.mobileView = "list");
  }
  startMeeting(channelId) {
    if (!this.closePreview(() => this.startMeeting(channelId))) return;
    this.teams.client?.openCall(channelId), this.mobileView = "conversation", this.meeting = true;
    let target = channelId ?? this.teams.state?.selectedChannelId;
    this.rail = this.teams.state?.chats.some((c) => c.id === target) ? "chat" : "teams";
  }
  selectChannel(id, retry = () => this.selectChannel(id)) {
    return this.closePreview(retry) ? (this.settingsOpen = false, this.addingTab = false, this.creatingChannel = false, this.teams.client?.select(id), this.teams.client?.search(""), this.meeting = false, this.tab = "posts", this.rail = this.teams.state?.chats.some((c) => c.id === id) ? "chat" : "teams", this.mobileView = "conversation", true) : false;
  }
  async backToConversationList() {
    this.mobileView = "list";
    let selector = this.rail === "chat" ? "office-ui-chat-sidebar" : "office-ui-channel-list";
    await this.updateComplete;
    let list = this.renderRoot.querySelector(selector);
    if (await list?.updateComplete, this.mobileView !== "list" || !list?.isConnected) return;
    let root = list.shadowRoot, current = root?.querySelector('button[aria-current="true"]');
    (current && !current.closest("[hidden]") ? current : root?.querySelector("button.toggle, button.new"))?.focus();
  }
  askSettings() {
    this.settingsOpen = true;
  }
  async closeSettings() {
    this.settingsOpen = false, await this.updateComplete, !(!this.isConnected || this.settingsOpen) && this.renderRoot.querySelector("office-ui-menu-button.settings-menu")?.shadowRoot?.querySelector("button")?.focus();
  }
  /**
   * The theme a host asks for (the `theme` prop of the bindings): it wins over the one the person
   * saved, and `undefined` gives that one back. While it is set, a choice in the settings dialog
   * still shows and is saved, until the host sets another theme.
   */
  setHostTheme(theme) {
    this.toggleAttribute("host-theme", theme !== void 0), this.theme = knownTheme(theme ?? this.savedTheme()), this.applyTheme();
  }
  savedTheme() {
    return safeStorage.getItem(this.themeStorageKey);
  }
  applyTheme() {
    this.theme === "system" ? this.removeAttribute("data-office-theme") : this.setAttribute("data-office-theme", this.theme);
  }
  /** Which screen the compact shell shows: the channel or call list, or the content itself. */
  mobileScreen(s) {
    return ["teams", "calls", "activity", "chat", "calendar"].includes(this.rail) && this.mobileView === "list" && !(this.meeting && s.call) ? "list" : "content";
  }
  handleActivityShortcut(event) {
    if (this.rail !== "activity" || this.settingsOpen) return false;
    let action = activityShortcut(event);
    if (action === void 0) return false;
    if (action === "readAll") {
      let client = this.teams.client;
      if (!client || !this.teams.state?.activityUnread) return false;
      client.markAllActivityRead();
    } else
      this.activityFilter = action;
    return true;
  }
  focusMessageSearch(event) {
    if (this.settingsOpen || !allowsTeamsShortcut(event, "search")) return false;
    let search = this.renderRoot.querySelector('.topbar input[type="search"]');
    return search ? (search.focus(), true) : false;
  }
  focusComposer(event) {
    if (this.settingsOpen || !allowsTeamsShortcut(event, "compose")) return false;
    let root = this.renderRoot.querySelector("main office-ui-chat-composer:not([disabled])")?.shadowRoot, input = root?.querySelector("textarea:not(:disabled)");
    return input ? (input.focus({ preventScroll: true }), root?.activeElement === input) : false;
  }
  // ---- template ---------------------------------------------------------------------------
  render() {
    if (this.popoutRequested)
      return this.popout ? html`<div class="popout-view">
						<teams-content-preview
							.detail=${this.popout}
							@teams-preview-close=${() => globalThis.close()}
						></teams-content-preview>
					</div>` : html`<p role="alert">${this.t("app.invalidPreview")}</p>`;
    if (this.signIn.phase !== "open") return this.signInScreen();
    let s = this.teams.state;
    if (!s) return this.welcome();
    let badges = {
      calls: s.channels.reduce((count, channel) => count + Number(channel.live), 0),
      activity: s.activityUnread,
      chat: s.chats.reduce((count, chat) => count + chat.unread, 0)
    };
    return html`
			<div
				class="shell"
				data-mobile-view=${this.mobileScreen(s)}
				@keydown=${(event) => {
      (this.focusMessageSearch(event) || this.focusComposer(event) || this.handleActivityShortcut(event) || moveTeamsRegion(this.renderRoot, event)) && event.preventDefault();
    }}
				@office-chat-open-tab=${(event) => {
      this.teams.state?.tabs.some((entry) => entry.id === event.detail.tabId) ? this.selectTab(event.detail.tabId) : this.notify(this.t("app.tabGone"));
    }}
			>
				${this.topbar(s)} ${this.schemaBanner(s)}
				<div class="body">
					<office-ui-app-rail
						.hideLabels=${!this.showAppNames}
						.items=${RAIL.map((i) => ({ ...i, label: this.t(i.label), ..."shortLabel" in i ? { shortLabel: this.t(i.shortLabel) } : {}, badge: badges[i.id] ?? 0 }))}
						selected=${this.rail}
						@office-rail-select=${(e) => this.selectRail(e.detail.id)}
					></office-ui-app-rail>
					<aside class="side" ?inert=${this.settingsOpen}>${this.sidebar(s)}</aside>
					<main class="main" ?inert=${this.settingsOpen}>${this.main(s)}</main>
					<teams-settings
						embedded
						?open=${this.settingsOpen}
						.config=${this.resolveConfig()}
						.theme=${this.theme}
						.fileOpenPreference=${this.fileOpenPreference}
						.chatDensity=${this.chatDensity}
						.showAppNames=${this.showAppNames}
						@teams-settings-app-names=${(event) => {
      typeof event.detail.show == "boolean" && (this.showAppNames = event.detail.show, safeStorage.setItem(
        this.themeStorageKey.replace("teams:theme:", "teams:app-names:"),
        String(this.showAppNames)
      ));
    }}
						@teams-settings-density=${(event) => {
      ["comfy", "compact"].includes(event.detail.density) && (this.chatDensity = event.detail.density, safeStorage.setItem(
        this.themeStorageKey.replace("teams:theme:", "teams:density:"),
        this.chatDensity
      ));
    }}
						@teams-settings-file-open=${(event) => {
      ["teams", "browser"].includes(event.detail.preference) && (this.fileOpenPreference = event.detail.preference, safeStorage.setItem(
        this.themeStorageKey.replace("teams:theme:", "teams:file-open:"),
        this.fileOpenPreference
      ));
    }}
						.followSettings=${s.threadFollowSettings}
						.notificationSettings=${s.notificationSettings}
						@teams-settings-notifications=${(event) => this.teams.client?.setNotificationSettings(event.detail)}
						.userName=${s.user.name}
						@teams-settings-theme=${(event) => {
      ["system", "light", "dark"].includes(event.detail.theme) && (this.theme = event.detail.theme, this.applyTheme(), safeStorage.setItem(this.themeStorageKey, this.theme));
    }}
						@teams-settings-follow=${(event) => this.teams.client?.setThreadFollowSettings(event.detail)}
						@teams-settings-close=${() => {
      this.closeSettings();
    }}
						@teams-settings-apply=${(e) => this.applySettings(e.detail.config)}
					></teams-settings>
				</div>
				<teams-create-channel-dialog
					?open=${this.creatingChannel}
					.create=${(name, description) => this.commitChannel(name, description, this.client)}
					@teams-create-channel-close=${() => this.creatingChannel = false}
				></teams-create-channel-dialog>
				${this.toast ? html`<div class="toast" role="status">${this.toast}</div>` : nothing}
				${this.activityToasts.length ? html`<div class="activity-toasts">${this.activityToasts.map((t) => this.activityToastView(t))}</div>` : nothing}
				${this.chatDialogs(s)} ${this.calendarDialogs(s)}
				<teams-add-tab-dialog
					.open=${this.addingTab}
					.client=${this.teams.client}
					.channelId=${s.selectedChannelId}
					.channelName=${s.channel?.name ?? ""}
					.files=${s.files}
					.add=${(name, content, channelId, client, postToChannel) => {
      if (client !== this.teams.client || client.getState().selectedChannelId !== channelId)
        return null;
      if (!this.closePreview()) return "canceled";
      let tab = client.addTab(name, content, { postToChannel });
      return tab && (this.retainedTab = tab, this.tab = tab.id, this.addingTab = false, this.creatingChannel = false), tab;
    }}
					@teams-add-tab-close=${() => this.addingTab = false}
				></teams-add-tab-dialog>
			</div>
		`;
  }
  signInScreen() {
    let flow = this.signIn;
    return html`<teams-sign-in
			.userId=${flow.userId}
			.notice=${flow.notice}
			.error=${flow.error}
			.retryAfter=${flow.retryAfterSec}
			?busy=${flow.busy}
			?checking=${flow.phase === "checking"}
			@teams-sign-in-submit=${(event) => {
      flow.submit(this.resolveConfig(), event.detail.userId, event.detail.credential);
    }}
		></teams-sign-in>`;
  }
  welcome() {
    return html`
			<div class="welcome">
				<form
					@submit=${(e) => {
      e.preventDefault();
      let name = new FormData(e.target).get("name")?.toString().trim();
      if (!name) return;
      let identity = { id: crypto.randomUUID(), name };
      saveIdentity(identity), this.identity = identity;
    }}
				>
					<span class="logo">T</span>
					<h1>${this.t("welcome.title")}</h1>
					<p>${this.t("welcome.pickName")}</p>
					<input
						name="name"
						placeholder=${this.t("welcome.yourName")}
						aria-label=${this.t("welcome.yourName")}
						maxlength="40"
						autocomplete="name"
						required
					/>
					<button type="submit">${this.t("welcome.continue")}</button>
				</form>
			</div>
		`;
  }
  /** A workspace written by a newer release is read-only here: say why instead of failing quietly. */
  isLocked(s) {
    return s.schema.state === "unsupported-schema";
  }
  schemaBanner(s) {
    return this.isLocked(s) ? html`<div class="schema-banner" role="alert" data-schema-banner>
					${this.t("app.schemaTooNew")}
				</div>` : nothing;
  }
  searchKey(event) {
    if (event.defaultPrevented || event.isComposing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey || event.key !== "ArrowDown" && event.key !== "ArrowUp" && event.key !== "Escape" || !(event.currentTarget instanceof HTMLElement))
      return;
    let input = event.currentTarget.querySelector('input[type="search"]');
    if (!input) return;
    if (event.key === "Escape") {
      if (!input.value) return;
      event.preventDefault(), event.stopPropagation(), this.teams.client?.search(""), input.focus();
      return;
    }
    let results = Array.from(
      event.currentTarget.querySelectorAll(".results button")
    );
    if (!results.length) return;
    let down = event.key === "ArrowDown", index = results.findIndex((button) => button === event.target);
    if (index < 0 && event.target !== input) return;
    event.preventDefault(), (event.target === input ? results.at(down ? 0 : -1) : !down && index === 0 ? input : results[index + (down ? 1 : -1)])?.focus();
  }
  topbar(s) {
    let noSearchResults = s.searchQuery !== "" && s.searchResults.length === 0;
    return html`
			<header class="topbar">
				<div class="brand"><span class="logo">T</span><span>${this.t("rail.teams")}</span></div>
				<div class="search" @keydown=${this.searchKey}>
					<input
						type="search"
						aria-keyshortcuts="Control+Alt+E"
						placeholder=${this.t("search.messages")}
						aria-label=${this.t("search.messages")}
						.value=${s.searchQuery}
						@input=${(e) => this.teams.client?.search(e.target.value)}
					/>
					<div class="search-status" aria-live="polite" aria-atomic="true">
						${noSearchResults ? this.t("search.none") : nothing}
					</div>
					${s.searchQuery ? html`<ul class="results" role="list" aria-label=${this.t("search.results")}>
									${noSearchResults ? html`<li class="none" aria-hidden="true">${this.t("search.none")}</li>` : repeat(
      s.searchResults,
      (h) => `${h.channelId}:${h.message.id}`,
      (h) => html`<li>
															<button
																type="button"
																@click=${() => {
        this.openSearchHit(h.channelId, h.message.id);
      }}
															>
																<strong>${h.message.authorName}</strong>
																<span class="in"
																	>${this.t("search.in", { where: `${s.chats.some((c) => c.id === h.channelId) ? "" : "# "}${h.channelName}` })}</span
																>
																<span class="snippet"
																	>${h.attachmentName ?? h.message.text.slice(0, 100)}</span
																>
															</button>
														</li>`
    )}
								</ul>` : nothing}
				</div>
				<div class="me">
					<office-ui-menu-button
						class="settings-menu"
						label=${this.t("app.settingsAndMore")}
						icon="more"
						icon-only
						@office-command=${(event) => {
      event.detail.command === "teams-settings" && this.askSettings();
    }}
					>
						<office-ui-menu-item
							label=${this.t("settings.title")}
							command="teams-settings"
						></office-ui-menu-item>
					</office-ui-menu-button>
					<teams-profile-menu
						.state=${s}
						.account=${this.signIn.session?.userId ?? ""}
						@teams-sign-out=${() => {
      this.signIn.signOut(this.resolveConfig());
    }}
						@teams-profile-status=${(event) => {
      let { availability, duration } = event.detail;
      isPresenceStatus(availability) && this.teams.client?.setAvailability(
        availability,
        isStatusDuration(duration) ? duration : "never"
      );
    }}
						@teams-profile-message=${(event) => this.teams.client?.setStatusMessage(
      String(event.detail.message ?? ""),
      isStatusDuration(event.detail.duration) ? event.detail.duration : "never"
    )}
						@teams-profile-idle=${(event) => this.teams.client?.setIdleMinutes(Number(event.detail.minutes))}
					></teams-profile-menu>
				</div>
			</header>
		`;
  }
  dismissToast(id) {
    clearTimeout(this.activityToastTimers.get(id)), this.activityToastTimers.delete(id), this.activityToasts = this.activityToasts.filter((t) => t.id !== id);
  }
  activityToastView(item) {
    return html`<div class="activity-toast" role="status" data-kind=${item.kind}>
			<span class="toast-text"
				><strong>${describeActivityIn(item, this.i18n)}</strong
				><span class="toast-preview">${item.preview}</span></span
			>
			<button
				type="button"
				@click=${() => {
      this.dismissToast(item.id), item.kind === "meeting" ? this.openMeeting(item.messageId) : this.openActivity(item.id);
    }}
			>
				${this.t("app.view")}
			</button>
			<button
				type="button"
				aria-label=${this.t("app.dismiss")}
				@click=${() => this.dismissToast(item.id)}
			>
				${icon("close")}
			</button>
		</div>`;
  }
  sidebar(s) {
    if (this.rail === "chat")
      return html`<office-ui-chat-sidebar
				.chats=${s.chats}
				selected-id=${s.selectedChannelId}
				@office-chat-select=${(e) => this.selectChannel(e.detail.id)}
				@office-chat-new=${() => this.newChat = !this.isLocked(s)}
			></office-ui-chat-sidebar>`;
    if (this.rail === "calendar")
      return html`<office-ui-calendar-agenda
					.meetings=${s.meetings}
					.zone=${s.viewerZone}
					@office-agenda-open=${(e) => this.meetingDetails = e.detail}
					@office-agenda-join=${(e) => {
        this.joinMeeting(e.detail.meetingId);
      }}
					@office-agenda-new=${() => this.meetingForm = { meetingId: "", start: 0 }}
				></office-ui-calendar-agenda>
				<button
					type="button"
					class="show-calendar"
					@click=${() => this.mobileView = "conversation"}
				>
					${icon("calendar")} ${this.t("app.openCalendar")}
				</button>`;
    if (this.rail === "activity")
      return html`<office-ui-activity-feed
				keyboard-shortcuts
				.items=${s.activity}
				.filter=${this.activityFilter}
				@office-activity-filter=${(e) => this.activityFilter = e.detail.filter}
				@office-activity-open=${(e) => {
        this.openActivity(e.detail.id);
      }}
				@office-activity-read=${(e) => this.teams.client?.markActivityRead(e.detail.id, e.detail.read)}
				@office-activity-read-all=${() => this.teams.client?.markAllActivityRead()}
			></office-ui-activity-feed>`;
    if (this.rail === "calls") {
      let live2 = s.channels.filter((c) => c.live);
      return html`
				<h2>${this.t("rail.calls")}</h2>
				<ul class="plain">
					${s.channels.map((c) => {
        let action = this.t(c.live ? "call.join" : "call.meetNow");
        return html`<li>
							<span># ${c.name}</span>
							<button
								type="button"
								class=${c.live ? "join live" : "join"}
								aria-label=${`${action} # ${c.name}`}
								@click=${() => this.startMeeting(c.id)}
							>
								${action}
							</button>
						</li>`;
      })}
				</ul>
				${live2.length === 0 ? html`<p class="hint">${this.t("app.nobodyInCall")}</p>` : nothing}
			`;
    }
    return html`
			<office-ui-channel-list
				selected-id=${s.selectedChannelId}
				.channels=${s.channels}
				@office-channel-select=${(e) => this.selectChannel(e.detail.id)}
				@office-channel-create=${this.createChannel}
			></office-ui-channel-list>
		`;
  }
  main(s) {
    return this.rail === "drafts" && this.teams.client ? draftList(
      s,
      this.teams.client,
      (context) => {
        this.resumeDraft(context);
      },
      this.i18n
    ) : this.preview ? html`<teams-content-preview
				.detail=${this.preview}
				.focusHeadingOnOpen=${ true}
				.embeds=${this.embeds}
				.saveCopy=${this.saveCopyFor(this.preview, s)}
				@teams-preview-close=${() => {
      this.closeMainPreview();
    }}
			></teams-content-preview>` : this.rail === "files" ? this.allFiles(s) : this.rail === "followed" && this.teams.client ? followedThreads(
      s,
      this.teams.client,
      (thread) => {
        this.selectChannel(thread.channelId) && this.openThread(thread.root.id);
      },
      this.followedUnreadOnly,
      (value) => {
        this.followedUnreadOnly = value;
      },
      this.i18n
    ) : s.call && this.meeting ? this.meetingView(s) : this.rail === "calendar" ? this.calendarMain(s) : this.rail === "chat" && !s.chats.some((c) => c.id === s.selectedChannelId) ? this.chatEmpty() : html`
			${s.call && !this.meeting ? html`<div class="callbar">
							${this.t("app.inCall", { where: this.callHeading(s.call) })}
							<button
								type="button"
								@click=${() => {
      s.call.kind === "meeting" ? this.closePreview(() => [this.rail, this.meeting] = ["calendar", true]) && ([this.rail, this.meeting] = ["calendar", true]) : this.selectChannel(s.call.channelId) && (this.meeting = true);
    }}
							>
								${this.t("app.returnToCall")}
							</button>
						</div>` : nothing}
			${this.conversation(s)}
		`;
  }
  conversation(s, compact = false) {
    let channel = s.channel, chat = s.chats.find((x) => x.id === s.selectedChannelId), c = this.teams.client, w = this.isLocked(s) ? null : c, compose = s.editing ?? s.replyingTo, sharedTab = s.tabs.find((t) => t.id === this.tab), visibleTabIds = ["posts", "files", ...s.tabs.map(({ id }) => id)], tabStop = [this.focusedChannelTab, this.tab].find((id) => id !== null && visibleTabIds.includes(id)) ?? "posts";
    sharedTab && (this.retainedTab = sharedTab);
    let activeTab = sharedTab ?? (this.retainedTab?.id === this.tab && this.retainedTab.channelId === s.selectedChannelId ? this.retainedTab : void 0);
    return html`
			${compact ? nothing : chat ? chatHeader(
      chat,
      {
        back: () => {
          this.backToConversationList();
        },
        call: () => this.startMeeting(),
        people: () => this.chatPeople = true
      },
      this.i18n
    ) : html`<header class="channel-head">
								<button
									type="button"
									class="back"
									aria-label=${this.t("app.backToChannels")}
									title=${this.t("app.backToChannels")}
									@click=${() => {
      this.backToConversationList();
    }}
								>
									${icon("back")}
								</button>
								<h1><span class="hash">#</span> ${channel?.name ?? this.t("app.noChannel")}</h1>
								<nav
									class="tabs"
									role="tablist"
									@keydown=${this.channelTabKey}
									@focusout=${this.channelTabBlur}
								>
									${["posts", "files"].map(
      (t) => html`<button
												type="button"
												role="tab"
												aria-selected=${String(this.tab === t)}
												tabindex=${tabStop === t ? 0 : -1}
												data-channel-tab=${t}
												@click=${() => this.selectTab(t)}
											>
												${this.t(t === "posts" ? "app.posts" : "app.shared")}
											</button>`
    )}
									${s.tabs.map((t) => html`<button type="button" role="tab" aria-selected=${String(this.tab === t.id)} tabindex=${tabStop === t.id ? 0 : -1} data-channel-tab=${t.id} @click=${() => this.selectTab(t.id)}>${t.name}</button>`)}
								</nav>
								<button
									type="button"
									aria-label=${this.t("app.addTab")}
									title=${this.t("app.addTab")}
									?disabled=${!channel}
									@click=${() => this.addingTab = !this.addingTab && !this.isLocked(s)}
								>
									+
								</button>
								${sharedTab ? html`<button
												type="button"
												data-tab-conversation
												aria-label=${this.t("app.tabConversation")}
												title=${this.t("app.tabConversation")}
												aria-expanded=${String(s.thread?.root.tabId === sharedTab.id)}
												@click=${async () => {
      if (s.thread?.root.tabId === sharedTab.id) {
        await this.closeThread();
        return;
      }
      if (!c?.openTabConversation(sharedTab.id)) {
        this.notify(this.t("app.tabConversationFailed"));
        return;
      }
      await Promise.resolve(), await this.updateComplete, this.shadowRoot?.querySelector("[data-thread-heading]")?.focus();
    }}
											>
												${icon("chat")}
											</button>` : nothing}
								${sharedTab && (sharedTab.createdBy === s.user.id || s.moderator) ? html`<office-ui-menu-button
												label=${this.t("app.tabOptions")}
												icon="more"
												icon-only
												@office-command=${(event) => {
      if (event.detail.command === "rename-tab")
        promptTeamsName(
          this.dialogs,
          this.t("app.tabNamePrompt"),
          sharedTab.name
        ).then((name) => {
          name && c?.renameTab(sharedTab.id, name);
        });
      else if (event.detail.command === "remove-tab") {
        if (!this.canLeaveContent()) return;
        confirmTeams(
          this.dialogs,
          this.t("app.confirmRemoveTab", { name: sharedTab.name }),
          { danger: true }
        ).then(async (ok) => {
          ok && c?.removeTab(sharedTab.id) && (this.openRequest++, this.preview = null, this.tab = "posts", await this.updateComplete, this.teams.state?.selectedChannelId === sharedTab.channelId && this.renderRoot.querySelector(
            '[data-channel-tab="posts"][aria-selected="true"]'
          )?.focus());
        });
      }
    }}
												><office-ui-menu-item
													label=${this.t("app.renameTab")}
													command="rename-tab"
												></office-ui-menu-item
												><office-ui-menu-item
													label=${this.t("app.removeTab")}
													command="remove-tab"
												></office-ui-menu-item
											></office-ui-menu-button>` : nothing}
								${channel && channel.kind === "channel" && (channel.createdBy === s.user.id || s.moderator) ? html`<office-ui-menu-button
												data-channel-options
												label=${this.t("app.channelOptions")}
												icon="more"
												icon-only
												@office-command=${(event) => {
      if (event.detail.command === "rename-channel")
        promptTeamsName(
          this.dialogs,
          this.t("app.channelNamePrompt"),
          channel.name
        ).then((name) => {
          name && c?.renameChannel(channel.id, name);
        });
      else if (event.detail.command === "archive-channel") {
        if (!this.canLeaveContent()) return;
        confirmTeams(
          this.dialogs,
          this.t("app.confirmArchiveChannel", { name: channel.name }),
          { danger: true }
        ).then((ok) => {
          ok && c === this.client && c?.archiveChannel(channel.id) && this.focusChannelHeading();
        });
      }
    }}
												><office-ui-menu-item
													label=${this.t("app.renameChannel")}
													command="rename-channel"
												></office-ui-menu-item
												><office-ui-menu-item
													label=${this.t("app.archiveChannel")}
													command="archive-channel"
												></office-ui-menu-item
											></office-ui-menu-button>` : nothing}
								<span class="topic">${channel?.topic ?? ""}</span>
								<div class="people" aria-label=${this.t("app.peopleOnline")}>
									${s.people.slice(0, 5).map((p) => html`<office-ui-avatar size="sm" name=${p.name} seed=${p.id} color=${p.color} presence=${p.availability}></office-ui-avatar>`)}
									${s.people.length > 5 ? html`<span class="more">+${s.people.length - 5}</span>` : nothing}
								</div>
								<button
									type="button"
									class="meet"
									?disabled=${!channel}
									@click=${() => this.startMeeting()}
								>
									${this.t(s.channels.find((x) => x.id === s.selectedChannelId)?.live ? "call.joinCall" : "call.meetNow")}
								</button>
							</header>`}
			${c ? messageTransfers(s, c, this.i18n) : nothing}
			${activeTab && !sharedTab && !compact ? html`<p role="status">${this.t("app.tabRemoved")}</p>` : nothing}
			${activeTab && !compact ? html`<div
							class="conversation-grid tab-conversation"
							data-thread=${String(s.thread?.root.tabId === activeTab.id)}
						>
							<div class="conversation-main">
								<teams-channel-tab
									.tab=${activeTab}
									.client=${c ?? null}
									.embeds=${this.embeds}
									.canSave=${s.canUploadFiles}
									@teams-preview-close=${() => this.selectTab("posts")}
								></teams-channel-tab>
							</div>
							${s.thread?.root.tabId === activeTab.id && c ? threadPane(
      s,
      c,
      (attachment) => {
        this.openFile(attachment);
      },
      () => {
        this.closeThread();
      },
      this.highlightId,
      this.i18n
    ) : nothing}
						</div>` : this.tab === "files" && !compact ? this.fileList(s.files, s) : html`<div class="conversation-grid" data-thread=${String(!!s.thread && !compact)}>
								<div class="conversation-main">
									${compact || s.pinned.length === 0 ? nothing : html`<teams-pinned-bar
													.pinned=${s.pinned}
													@teams-pinned-open=${(e) => {
      this.revealMessage(e.detail.messageId);
    }}
													@teams-pinned-unpin=${(e) => w?.unpinMessage(e.detail.messageId)}
												></teams-pinned-bar>`}
									<office-ui-chat-list
										.messages=${compact ? s.messages : s.posts}
										.replyCounts=${compact ? {} : s.replyCounts}
										.pinnedIds=${s.pinned.map((p) => p.message.id)}
										self-id=${s.user.id}
										?moderator=${s.moderator}
										.highlightId=${this.highlightId}
										.meetings=${meetingCards(s.meetings, Date.now())}
										@office-chat-meeting=${(e) => e.detail.action === "join" ? void this.joinMeeting(e.detail.meetingId) : this.openMeeting(e.detail.meetingId)}
										@office-chat-pin=${(e) => w?.pinMessage(e.detail.messageId)}
										@office-chat-unpin=${(e) => w?.unpinMessage(e.detail.messageId)}
										@office-chat-react=${(e) => w?.toggleReaction(e.detail.messageId, e.detail.emoji)}
										@office-chat-thread=${(e) => {
      this.openThread(e.detail.messageId);
    }}
										@office-chat-reply=${(e) => compact ? w?.startReply(e.detail.messageId) : w ? void this.openThread(e.detail.messageId, "reply") : void 0}
										@office-chat-edit=${(e) => compact ? w?.startEdit(e.detail.messageId) : w ? void this.openThread(e.detail.messageId, "edit") : void 0}
										@office-chat-delete=${(e) => {
      confirmTeams(this.dialogs, this.t(e.detail.moderation ? "chat.confirmHide" : "chat.confirmDelete"), { confirmKey: "chat.delete", danger: true }).then((ok) => ok && w?.deleteMessage(e.detail.messageId));
    }}
										@office-chat-open-file=${(e) => this.openFile(e.detail.attachment)}
									></office-ui-chat-list>
									${s.thread && !compact ? nothing : html`<office-ui-chat-composer
													.focusShortcut=${ true}
													.typing=${s.typing}
													.replyingTo=${s.replyingTo?.authorName ?? null}
													.editing=${s.editing !== null}
													.value=${s.draft.text}
													.files=${s.draft.files}
													.missingFiles=${s.draft.missingFiles}
													.mentionTargets=${s.mentionTargets}
													@office-chat-draft=${(e) => c?.setDraft(e.detail)}
													?disabled=${!channel || !w}
													placeholder=${chat ? this.t("app.messageTo", { name: chat.title }) : channel ? this.t("app.messageTo", { name: `# ${channel.name}` }) : this.t("app.createChannelFirst")}
													@office-chat-typing=${() => c?.notifyTyping()}
													@office-chat-cancel=${() => c?.cancelCompose()}
													@office-chat-send=${(e) => {
      c?.send(e.detail);
    }}
													data-compose=${compose ? "on" : "off"}
												></office-ui-chat-composer>`}
								</div>
								${!compact && c ? threadPane(
      s,
      c,
      (attachment) => {
        this.openFile(attachment);
      },
      () => {
        this.closeThread();
      },
      this.highlightId,
      this.i18n
    ) : nothing}
							</div>`}
		`;
  }
  channelTabKey(event) {
    if (!(event.currentTarget instanceof HTMLElement) || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey || !["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key))
      return;
    let buttons = Array.from(
      event.currentTarget.querySelectorAll("[data-channel-tab]")
    ), current = buttons.findIndex((button2) => button2 === event.target);
    if (current < 0) return;
    let next = event.key === "Home" ? 0 : event.key === "End" ? buttons.length - 1 : (current + (event.key === "ArrowLeft" ? -1 : 1) + buttons.length) % buttons.length, button = buttons[next];
    button && (event.preventDefault(), this.focusedChannelTab = button.dataset.channelTab ?? null, button.focus());
  }
  channelTabBlur(event) {
    event.currentTarget instanceof HTMLElement && !(event.relatedTarget instanceof Node && event.currentTarget.contains(event.relatedTarget)) && (this.focusedChannelTab = null);
  }
  selectTab(id) {
    this.closePreview(() => this.selectTab(id)) && (this.teams.client?.closeThread(), this.tab = id, this.addingTab = false, this.creatingChannel = false);
  }
  async openSearchHit(channelId, id) {
    this.selectChannel(channelId, () => {
      this.openSearchHit(channelId, id);
    }) && (await Promise.resolve(), this.teams.state?.selectedChannelId === channelId && await this.revealMessage(id, true));
  }
  /** Scroll a message into view and highlight it, opening its thread when needed. */
  async revealMessage(id, openRootThread = false) {
    let message = this.teams.state?.messages.find((m) => m.id === id);
    if (!message) return;
    let useThread = !!message.replyTo || openRootThread;
    if (useThread && await this.openThread(id), this.teams.state?.selectedChannelId !== message.channelId) return;
    this.highlightId = id, clearTimeout(this.highlightTimer), this.highlightTimer = setTimeout(() => this.highlightId = "", 2500), await this.updateComplete;
    let lists = this.renderRoot.querySelectorAll(
      useThread ? ".thread-pane office-ui-chat-list" : "office-ui-chat-list"
    );
    for (let list of lists) {
      await list.updateComplete;
      let row = list.shadowRoot?.querySelector(
        `[data-message-id="${CSS.escape(id)}"]`
      );
      if (row) {
        row.focus({ preventScroll: true }), row.scrollIntoView({ block: "center" });
        break;
      }
    }
  }
  /** Open an Activity item: its channel or thread, scrolled to the message, and mark it read. */
  async openActivity(id) {
    let c = this.teams.client, item = c?.getState().activity.find((entry) => entry.id === id);
    !c || !item || !this.closePreview(() => {
      this.openActivity(id);
    }) || (c.markActivityRead(id), this.settingsOpen = false, this.addingTab = false, this.creatingChannel = false, this.meeting = false, this.tab = "posts", this.mobileView = "conversation", c.select(item.channelId), c.search(""), item.rootId === item.messageId && c.closeThread(), await new Promise((resolve) => setTimeout(resolve, 0)), await this.updateComplete, await this.revealMessage(item.messageId));
  }
  async openThread(id, action) {
    let client = this.teams.client;
    client?.openThread(id), action === "reply" && client?.startReply(id), action === "edit" && client?.startEdit(id), await Promise.resolve(), await this.updateComplete, this.shadowRoot?.querySelector("[data-thread-heading]")?.focus();
  }
  callHeading(call) {
    return call.kind === "channel" ? `# ${call.channelName}` : call.channelName;
  }
  /** Teams rail: if a chat is selected, go back to the channel you were in. */
  leaveChatSelection() {
    let st = this.teams.state, c = this.teams.client;
    if (!st || !c || !st.chats.some((x) => x.id === st.selectedChannelId)) return;
    let target = st.channels.some((x) => x.id === this.lastChannelId) ? this.lastChannelId : st.channels[0]?.id;
    target && c.select(target);
  }
  chatEmpty() {
    return html`<div class="empty-main">
			<h1>${this.t("rail.chat")}</h1>
			<p>${this.t("app.pickChat")}</p>
			<button type="button" @click=${() => this.newChat = true}>${this.t("chat.new")}</button>
		</div>`;
  }
  commitChat(ids, name) {
    let c = this.client;
    return !c || !this.closePreview() || !c.createGroupChat(ids, name) ? false : (this.newChat = false, this.rail = "chat", this.meeting = false, this.tab = "posts", this.mobileView = "conversation", true);
  }
  chatDialogs(s) {
    let c = this.teams.client, chat = s.chats.find((x) => x.id === s.selectedChannelId) ?? null;
    return html`
			<teams-new-chat-dialog
				?open=${this.newChat}
				.contacts=${s.contacts}
				.create=${(ids, name) => this.commitChat(ids, name)}
				@teams-dialog-close=${() => this.newChat = false}
			></teams-new-chat-dialog>
			<teams-chat-people-dialog
				?open=${this.chatPeople && chat !== null}
				.chat=${chat}
				.contacts=${s.contacts}
				?moderator=${s.moderator}
				@teams-chat-rename=${(e) => c?.renameChat(e.detail.id, e.detail.name)}
				@teams-chat-add=${(e) => c?.addToChat(e.detail.id, e.detail.userIds)}
				@teams-chat-remove=${(e) => c?.removeFromChat(e.detail.id, e.detail.userId)}
				@teams-chat-leave=${(e) => {
      confirmTeams(this.dialogs, this.t("chatPeople.confirmLeave"), { danger: true }).then(
        (ok) => {
          ok && c?.leaveChat(e.detail.id) && (this.chatPeople = false, this.mobileView = "list");
        }
      );
    }}
				@teams-dialog-close=${() => this.chatPeople = false}
			></teams-chat-people-dialog>
		`;
  }
  // ---- calendar ---------------------------------------------------------------------------
  calendarMain(s) {
    return html`
			<div class="calendar-back">
				<button type="button" @click=${() => this.mobileView = "list"}>
					${icon("back")} ${this.t("app.upcoming")}
				</button>
			</div>
			<office-ui-calendar-view
				.meetings=${s.meetings}
				.zone=${s.viewerZone}
				@office-calendar-open=${(e) => this.meetingDetails = e.detail}
				@office-calendar-new=${(e) => this.meetingForm = { meetingId: "", start: e.detail.start }}
			></office-ui-calendar-view>
		`;
  }
  /** Open the calendar on a meeting's details, for example from its reminder. */
  openMeeting(meetingId, start = 0) {
    this.closePreview(() => this.openMeeting(meetingId, start)) && (this.settingsOpen = false, this.meeting = false, this.rail = "calendar", this.mobileView = "conversation", this.meetingDetails = { meetingId, start });
  }
  async joinMeeting(meetingId) {
    this.closePreview(() => {
      this.joinMeeting(meetingId);
    }) && (this.meetingDetails = null, this.settingsOpen = false, await this.teams.client?.joinMeeting(meetingId) && (this.meeting = true, this.rail = "calendar", this.mobileView = "conversation"));
  }
  saveMeeting(form, id, occurrence) {
    let c = this.client;
    return !c || !(id && occurrence ? c.editOccurrence(id, occurrence, {
      start: form.start,
      end: form.end,
      title: form.title,
      ...form.description !== void 0 ? { description: form.description } : {}
    }) : id ? c.updateMeeting(id, form) : c.createMeeting(form)) ? false : (this.meetingForm = null, true);
  }
  calendarDialogs(s) {
    let c = this.teams.client, editing = this.meetingForm?.meetingId ? s.meetings.find((m) => m.id === this.meetingForm?.meetingId) ?? null : null, details = this.meetingDetails ? s.meetings.find((m) => m.id === this.meetingDetails?.meetingId) ?? null : null;
    return html`
			<teams-meeting-dialog
				?open=${this.meetingForm !== null}
				.meeting=${editing}
				.start=${this.meetingForm?.start ?? 0}
				.occurrence=${this.meetingForm?.occurrence ?? 0}
				.contacts=${s.contacts}
				.channels=${s.channels.map((ch) => ({ id: ch.id, name: ch.name }))}
				.save=${(form, id, occurrence) => this.saveMeeting(form, id, occurrence)}
				@teams-dialog-close=${() => this.meetingForm = null}
			></teams-meeting-dialog>
			<teams-meeting-details
				?open=${details !== null}
				.meeting=${details}
				.occurrenceStart=${this.meetingDetails?.start ?? 0}
				.occurrenceId=${this.meetingDetails?.recurrenceId}
				.zone=${s.viewerZone}
				.channelName=${s.channels.find((ch) => ch.id === details?.channelId)?.name ?? ""}
				@teams-meeting-join=${(e) => {
      this.joinMeeting(e.detail.meetingId);
    }}
				@teams-meeting-chat=${(e) => {
      let target = s.meetings.find((m) => m.id === e.detail.meetingId), conversation = target?.chatId ?? target?.channelId;
      this.meetingDetails = null, conversation && this.selectChannel(conversation);
    }}
				@teams-meeting-edit=${(e) => {
      let { meetingId, scope, recurrenceId } = e.detail, shown = this.meetingDetails?.start ?? 0;
      this.meetingDetails = null, this.meetingForm = scope === "occurrence" ? { meetingId, start: shown, occurrence: recurrenceId } : { meetingId, start: 0 };
    }}
				@teams-meeting-cancel=${(e) => {
      let { meetingId, scope, recurrenceId } = e.detail;
      if (scope === "occurrence") {
        c?.cancelOccurrence(meetingId, recurrenceId) && (this.meetingDetails = null);
        return;
      }
      let ask = details?.repeat === "none" ? this.t("details.confirmCancel") : this.t("details.confirmCancelSeries");
      confirmTeams(this.dialogs, ask, { danger: true }).then((ok) => {
        ok && c?.cancelMeeting(meetingId) && (this.meetingDetails = null);
      });
    }}
				@teams-meeting-ics=${(e) => {
      let file = c?.meetingIcs(e.detail.meetingId);
      (!file || !downloadIcs(file.name, file.text)) && e.preventDefault();
    }}
				@teams-dialog-close=${() => this.meetingDetails = null}
			></teams-meeting-details>
		`;
  }
  async resumeDraft(context) {
    if (!this.closePreview(() => {
      this.resumeDraft(context);
    }) || !this.teams.client?.openDraft(context))
      return;
    this.rail = this.teams.state?.chats.some((chat) => chat.id === context.channelId) ? "chat" : "teams", this.tab = "posts", this.meeting = false, this.mobileView = "conversation", await this.updateComplete;
    let composer = this.renderRoot.querySelector("office-ui-chat-composer");
    await composer?.updateComplete, composer?.shadowRoot?.querySelector("textarea")?.focus();
  }
  async closeThread() {
    let client = this.teams.client, root = client?.getState().thread?.root.id;
    client?.closeThread(), await Promise.resolve(), await this.updateComplete;
    let tabButton = this.shadowRoot?.querySelector("[data-tab-conversation]");
    if (tabButton) {
      tabButton.focus();
      return;
    }
    let list = this.shadowRoot?.querySelector(".conversation-main office-ui-chat-list"), message = Array.from(
      list?.shadowRoot?.querySelectorAll("[data-message-id]") ?? []
    ).find((element) => element.dataset.messageId === root);
    (message?.querySelector(".thread-link") ?? message?.querySelector('[data-action="reply"]'))?.focus();
  }
  pinFile(file) {
    if (!this.selectChannel(file.channelId ?? this.teams.state?.selectedChannelId ?? "")) return;
    let tab = this.teams.client?.addTab(
      file.name,
      { type: "file", attachment: file },
      { postToChannel: true }
    );
    tab ? this.selectTab(tab.id) : this.notify(this.t("app.pinNeedsUrl"));
  }
  saveCopyFor(detail, state) {
    let client = this.teams.client, channelId = detail.channelId;
    if (!(!client || !channelId || !state.canUploadFiles))
      return async (file, options) => {
        await client.saveFileCopy(channelId, file, options);
      };
  }
  fileList(files, state) {
    return html`<teams-files-panel
			.client=${this.teams.client}
			.files=${files}
			.channelId=${state.selectedChannelId}
			.channelName=${state.channel?.name ?? ""}
			.canUpload=${state.canUploadFiles}
			@teams-files-open=${(event) => {
      this.openFile(event.detail.attachment, event.detail.mode);
    }}
			@teams-files-browser=${(event) => {
      this.openFile(event.detail.attachment, "browser");
    }}
			@teams-files-pin=${(event) => this.pinFile(event.detail.attachment)}
		></teams-files-panel>`;
  }
  allFiles(s) {
    return html`<header class="channel-head">
				<h1>${this.t("rail.files")}</h1>
				<span class="topic">${this.t("app.sharedAcross")}</span>
			</header>
			${this.fileList(s.allFiles, s)}`;
  }
  meetingView(s) {
    let call = s.call;
    if (call.phase === "prejoin")
      return html`
				<office-ui-prejoin
					heading=${this.callHeading(call)}
					name=${s.user.name}
					.preview=${call.preview}
					?audio=${call.prejoin.audio}
					?video=${call.prejoin.video}
					@office-prejoin-change=${(e) => {
        this.teams.client?.setPrejoin(e.detail);
      }}
					@office-prejoin-join=${() => {
        this.teams.client?.joinCall();
      }}
					@office-prejoin-cancel=${() => (this.meeting = false, this.teams.client?.leaveCall())}
				></office-ui-prejoin>
			`;
    let self = call.self;
    return html`
			<section class="meeting">
				<office-ui-call-controls
					heading=${this.callHeading(call)}
					started-at=${call.startedAt ?? 0}
					?mic=${self?.state.audio}
					?camera=${self?.state.video}
					?screen=${self?.state.screen}
					?hand=${self?.state.hand}
					?share-unavailable=${typeof navigator.mediaDevices?.getDisplayMedia != "function"}
					panel=${this.panel}
					@office-call-action=${(e) => this.onCallAction(e.detail.action)}
				></office-ui-call-controls>
				<div class="stage">
					<office-ui-call-grid
						.participants=${call.participants.map((p) => ({
      id: p.id,
      name: p.name,
      self: p.self,
      stream: p.stream,
      audio: p.state.audio,
      video: p.state.video,
      screen: p.state.screen,
      hand: p.state.hand,
      connection: p.connection
    }))}
					></office-ui-call-grid>
					${this.panel === "chat" ? html`<aside class="panel chat">${this.conversation(s, true)}</aside>` : this.panel === "people" ? html`<aside class="panel people-panel">
										<h2>${this.t("app.peopleCount", { count: call.participants.length })}</h2>
										<ul class="plain">
											${call.participants.map(
      (p) => html`<li>
														<office-ui-avatar
															size="sm"
															name=${p.name}
															seed=${p.id}
														></office-ui-avatar>
														<span
															>${p.self ? this.t("common.nameYou", { name: p.name }) : p.name}</span
														>
														${p.state.hand ? html`<span title=${this.t("call.handRaised")}>✋</span>` : nothing}
													</li>`
    )}
										</ul>
									</aside>` : nothing}
				</div>
			</section>
		`;
  }
}, defineTeamsApp = definer("teams-app", () => TeamsApp);

// src/teams/app/handle.ts
var NOT_MOUNTED = "Teams is not mounted", TEAMS_HANDLE = {
  element: "get",
  client: { fallback: null },
  getState: "optional-call",
  subscribe: "call",
  connect: "call",
  disconnect: "optional-call",
  selectChannel: "call",
  send: "async",
  startCall: "call",
  leaveCall: "optional-call",
  previewContent: "call",
  focus: "optional-call"
}, TEAMS_HANDLE_OPTIONS = { message: NOT_MOUNTED };
function teamsHandle(el) {
  return {
    element: el,
    get client() {
      return el.client;
    },
    getState: () => el.getState(),
    subscribe: (listener) => el.subscribeState(listener),
    connect: () => el.connect(),
    disconnect: () => el.disconnect(),
    selectChannel: (id) => el.openChannel(id),
    send: async (input) => {
      let client = el.client;
      if (!client) throw new Error("Teams is not connected");
      await client.send(input);
    },
    startCall: (channelId) => el.startCall(channelId),
    leaveCall: () => el.client?.leaveCall(),
    previewContent: (detail) => el.previewContent(detail),
    focus: () => {
      el.focusWorkspace();
    }
  };
}
var TEAMS_STATE = {
  read: (el) => el.getState(),
  subscribe: (el, onChange) => el.subscribeState(onChange),
  same: Object.is
};
function teamsStateStore(source) {
  if (!source) return { subscribe: () => () => {
  }, getSnapshot: () => null };
  let shared = stateOf(source);
  return shared || {
    subscribe: (listener) => source.subscribe(listener),
    getSnapshot: () => source.getState() ?? null
  };
}
function teamsStateSource(source) {
  return "subscribeState" in source ? { getState: () => source.getState(), subscribe: (l) => source.subscribeState(l) } : source;
}

// src/teams/app/bind.ts
var TEAMS_CONTRACT = {
  props: {
    workspaceId: { forward: "changed", fallback: "demo" },
    userName: { forward: "changed", fallback: "" },
    userId: { forward: "changed", fallback: "" },
    locale: { forward: "changed", fallback: "" },
    // No theme at first is not a change: the element keeps the theme the person saved.
    theme: {
      forward: "changed",
      initial: void 0,
      apply: (el, value) => el.setHostTheme(value)
    },
    // `null` clears the server settings; an omitted config keeps the dialog's or local mode.
    config: { forward: "defined" },
    uploadFile: { forward: "changed" },
    openers: { forward: "changed", apply: (el, value) => el.openers = value ?? {} },
    embeds: { forward: "changed", apply: (el, value) => el.embeds = value ?? {} }
  },
  events: {
    "teams-ready": { option: "onReady" },
    "teams-open-file": { option: "onOpenFile", args: eventArgs.detailAndEvent },
    "teams-config-change": { option: "onConfigChange" },
    "teams-client-change": { option: "onClientChange" },
    "teams-status-change": { option: "onStatusChange" },
    "teams-error": { option: "onError" },
    "teams-signed-in": { option: "onSignedIn" },
    "teams-signed-out": { option: "onSignedOut" },
    "teams-session-ended": { option: "onSessionEnded" }
  },
  handle: TEAMS_HANDLE,
  state: TEAMS_STATE,
  // The standard callbacks are Teams events already (`teams-ready`, `teams-error`), so the kit
  // delivers each once, through the event, never a second time through the slot.
  lifecycle: { onReady: "teams-ready", onError: "teams-error" }
}, TEAMS_DEFAULT_RULES = {
  theme: { from: "theme" },
  locale: { from: "locale", rest: "" }
};
function applyTeamsProps(el, props, prev = {}) {
  let next = props, before = prev;
  for (let [key, rule] of Object.entries(TEAMS_CONTRACT.props)) {
    let value = next[key];
    if (value === before[key] || rule.forward === "defined" && value === void 0) continue;
    let written = value === void 0 && rule.fallback !== void 0 ? rule.fallback : value;
    rule.apply ? rule.apply(el, written) : el[key] = written;
  }
}
function listenTeamsEvents(el, get) {
  let unlisten = listenEvents(el, TEAMS_CONTRACT.events, get);
  return () => unlisten();
}
function pickTeamsProps(source) {
  let picked = pickProps(TEAMS_CONTRACT, source, true);
  return source.className && (picked.className = source.className), picked;
}
function bindTeams(el, get) {
  let className, bound = bindElement(el, TEAMS_CONTRACT, get);
  return {
    update(next) {
      bound.update(next), syncClassName(el, className, next.className), className = next.className;
    },
    destroy: () => bound.unlisten()
  };
}
function mountTeamsElement(host, options = {}) {
  defineTeamsApp();
  let el = host.ownerDocument.createElement("teams-app");
  el.style.display = "block", el.style.height = "100%";
  let current = options, binding = bindTeams(el, () => current);
  binding.update(pickTeamsProps(current)), host.append(el);
  let handle = teamsHandle(el);
  return Object.defineProperties(
    {
      update(next) {
        current = next, binding.update(pickTeamsProps(next));
      },
      destroy() {
        binding.destroy(), el.remove();
      }
    },
    Object.getOwnPropertyDescriptors(handle)
  );
}
function createTeams(options) {
  return createTeamsClient({ storage: safeStorage, ...options });
}

// src/teams/index.ts
var TEAMS_TAGS = [
  "office-ui-avatar",
  "office-ui-app-rail",
  "office-ui-activity-feed",
  "office-ui-channel-list",
  "office-ui-chat-list",
  "office-ui-chat-composer",
  "office-ui-prejoin",
  "office-ui-call-grid",
  "office-ui-call-controls",
  "office-ui-chat-sidebar",
  "office-ui-people-picker",
  "office-ui-calendar-view",
  "office-ui-calendar-agenda"
];
function registerTeams() {
  defineAvatar(), defineAppRail(), defineActivityFeed(), defineChannelList(), defineChatList(), defineChatComposer(), definePrejoin(), defineCallGrid(), defineCallControls(), defineChatSidebar(), definePeoplePicker(), defineCalendarView(), defineCalendarAgenda();
}

export { EMOJI, OfficeUiActivityFeed, OfficeUiAppRail, OfficeUiAvatar, OfficeUiCalendarAgenda, OfficeUiCalendarView, OfficeUiCallControls, OfficeUiCallGrid, OfficeUiChannelList, OfficeUiChatComposer, OfficeUiChatList, OfficeUiChatSidebar, OfficeUiPeoplePicker, OfficeUiPrejoin, QUICK_REACTIONS, TEAMS_CONTRACT, TEAMS_DEFAULT_RULES, TEAMS_HANDLE, TEAMS_HANDLE_OPTIONS, TEAMS_STATE, TEAMS_TAGS, TeamsApp, TeamsChannelTab, TeamsContentPreview, TeamsController, TeamsElement, TeamsFilesPanel, TeamsSettings, activityTime, applyTeamsProps, bindTeams, colorFor, confirmTeams, createTeams, dayKind, dayLabel, defineActivityFeed, defineAppRail, defineAvatar, defineCalendarAgenda, defineCalendarView, defineCallControls, defineCallGrid, defineChannelList, defineChatComposer, defineChatList, defineChatSidebar, definePeoplePicker, definePrejoin, defineTeamsApp, defineTeamsChannelTab, defineTeamsContentPreview, defineTeamsFilesPanel, defineTeamsSettings, formatElapsed, formatMeetingTimes, formatSize, formatTime, formatWhen, icon, listenTeamsEvents, loadConfig, loadIdentity, meetingCards, mountTeamsElement, parseIceLines, pickTeamsProps, promptTeamsName, registerTeams, safeStorage, saveConfig, saveIdentity, teamsHandle, teamsStateSource, teamsStateStore, withStyles };
