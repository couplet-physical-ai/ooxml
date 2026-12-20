import { registerTeams, meetingCards, confirmTeams, promptTeamsName } from '../chunk-A5HWEH62.js';
import '../chunk-JM7A3U7B.js';
import { teamsI18n } from '../chunk-HTV3INCR.js';
import '../chunk-EHK5NIEB.js';
import '../chunk-VDVXF3BW.js';
import '../chunk-BBPZZE7Q.js';
import '../chunk-GNK4RELN.js';
import '../chunk-KELTLSIO.js';
import '../chunk-MZW4NEOO.js';
import { installOfficeUiTheme } from '../chunk-EI3LIISV.js';
import '../chunk-CTSB7KYE.js';
import '../chunk-MAEH2HZS.js';
import '../chunk-UBTDBINW.js';
import '../chunk-CNLG6MPB.js';
import '../chunk-LC3J4FK3.js';
import '../chunk-5M7LW5LN.js';
import '../chunk-BLDJNF5J.js';
import '../chunk-442Y4HNT.js';
import '../chunk-RC3W3CDI.js';
import '../chunk-O2P4IQXC.js';
import { render, nothing, html } from 'lit';

var TEAMS_BLOCKS = [
  "channels",
  "messages",
  "composer",
  "prejoin",
  "call-controls",
  "call"
], isHandle = (source) => "element" in source, clientOf = (source) => source ? isHandle(source) ? source.client : source : null, callHeading = (call) => call.kind === "channel" ? `# ${call.channelName}` : call.channelName;
async function openAttachment({ client, options, state }, attachment) {
  let url = await client.fileUrl(attachment), channelId = attachment.channelId ?? state.selectedChannelId, detail = { attachment, url, ...channelId ? { channelId } : {} };
  if (options.onOpenFile) return options.onOpenFile(detail);
  url && globalThis.open?.(url, "_blank", "noopener");
}
function channels({ state, client, source, options, i18n, host }) {
  let select = (id) => {
    isHandle(source) ? source.selectChannel(id) : client.select(id);
  }, create = () => {
    if (options.onCreateChannel) return options.onCreateChannel();
    promptTeamsName({ t: i18n.t, host }, i18n.t("channel.name"), "").then((name) => {
      name && client.createChannel(name);
    });
  };
  return html`<office-ui-channel-list
		locale=${options.locale ?? ""}
		selected-id=${state.selectedChannelId}
		.channels=${state.channels}
		@office-channel-select=${(e) => select(e.detail.id)}
		@office-channel-create=${create}
	></office-ui-channel-list>`;
}
function messages(context) {
  let { state, client, options, i18n, host } = context, remove = (messageId, moderation) => {
    if (options.onDeleteMessage) return options.onDeleteMessage(messageId);
    let question = i18n.t(moderation ? "chat.confirmHide" : "chat.confirmDelete");
    confirmTeams({ t: i18n.t, host }, question, {
      confirmKey: "chat.delete",
      danger: true
    }).then((ok) => ok && client.deleteMessage(messageId));
  };
  return html`<office-ui-chat-list
		locale=${options.locale ?? ""}
		.messages=${state.posts}
		.replyCounts=${state.replyCounts}
		.pinnedIds=${state.pinned.map((p) => p.message.id)}
		self-id=${state.user.id}
		?moderator=${state.moderator}
		.meetings=${meetingCards(state.meetings, Date.now())}
		@office-chat-meeting=${(e) => e.detail.action === "join" ? void client.joinMeeting(e.detail.meetingId) : void 0}
		@office-chat-pin=${(e) => client.pinMessage(e.detail.messageId)}
		@office-chat-unpin=${(e) => client.unpinMessage(e.detail.messageId)}
		@office-chat-react=${(e) => client.toggleReaction(e.detail.messageId, e.detail.emoji)}
		@office-chat-thread=${(e) => client.openThread(e.detail.messageId)}
		@office-chat-reply=${(e) => client.startReply(e.detail.messageId)}
		@office-chat-edit=${(e) => client.startEdit(e.detail.messageId)}
		@office-chat-delete=${(e) => remove(e.detail.messageId, e.detail.moderation)}
		@office-chat-open-file=${(e) => {
    openAttachment(context, e.detail.attachment);
  }}
	></office-ui-chat-list>`;
}
function composer({ state, client, options, i18n }) {
  let chat = state.chats.find((c) => c.id === state.selectedChannelId), channel = state.channel, placeholder = chat ? i18n.t("app.messageTo", { name: chat.title }) : channel ? i18n.t("app.messageTo", { name: `# ${channel.name}` }) : i18n.t("app.createChannelFirst");
  return html`<office-ui-chat-composer
		locale=${options.locale ?? ""}
		.typing=${state.typing}
		.replyingTo=${state.replyingTo?.authorName ?? null}
		.editing=${state.editing !== null}
		.value=${state.draft.text}
		.files=${state.draft.files}
		.missingFiles=${state.draft.missingFiles}
		.mentionTargets=${state.mentionTargets}
		?disabled=${!channel}
		placeholder=${placeholder}
		@office-chat-draft=${(e) => client.setDraft(e.detail)}
		@office-chat-typing=${() => client.notifyTyping()}
		@office-chat-cancel=${() => client.cancelCompose()}
		@office-chat-send=${(e) => {
    client.send(e.detail);
  }}
	></office-ui-chat-composer>`;
}
function prejoin({ state, client, options }) {
  let call = state.call;
  return call?.phase !== "prejoin" ? nothing : html`<office-ui-prejoin
		locale=${options.locale ?? ""}
		heading=${callHeading(call)}
		name=${state.user.name}
		.preview=${call.preview}
		?audio=${call.prejoin.audio}
		?video=${call.prejoin.video}
		@office-prejoin-change=${(e) => {
    client.setPrejoin(e.detail);
  }}
		@office-prejoin-join=${() => {
    client.joinCall();
  }}
		@office-prejoin-cancel=${() => client.leaveCall()}
	></office-ui-prejoin>`;
}
function callControls({ state, client, options }) {
  let call = state.call;
  if (!call || call.phase === "prejoin") return nothing;
  let self = call.self, act = (action) => {
    action === "chat" || action === "people" ? options.onCallPanel?.(action) : action === "leave" ? client.leaveCall() : action === "mic" ? client.toggleMic() : action === "camera" ? client.toggleCamera() : action === "screen" ? client.toggleScreenShare() : action === "hand" && client.toggleHand();
  };
  return html`<office-ui-call-controls
		locale=${options.locale ?? ""}
		heading=${callHeading(call)}
		started-at=${call.startedAt ?? 0}
		?mic=${self?.state.audio}
		?camera=${self?.state.video}
		?screen=${self?.state.screen}
		?hand=${self?.state.hand}
		?share-unavailable=${typeof navigator.mediaDevices?.getDisplayMedia != "function"}
		@office-call-action=${(e) => act(e.detail.action)}
	></office-ui-call-controls>`;
}
function callStage({ state, options }) {
  let call = state.call;
  return !call || call.phase === "prejoin" ? nothing : html`<office-ui-call-grid
		locale=${options.locale ?? ""}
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
	></office-ui-call-grid>`;
}
var RENDERERS = {
  channels,
  messages,
  composer,
  prejoin,
  "call-controls": callControls,
  call: callStage
};
function renderTeamsBlock(host, kind, source, options = {}) {
  let client = clientOf(source), state = source?.getState() ?? null, i18n = teamsI18n(options.locale);
  render(
    source && client && state ? RENDERERS[kind]({ state, client, source, options, i18n, host }) : nothing,
    host
  );
}

// src/teams/app/blocks.ts
function createTeamsBlocks(source = null, options = {}) {
  installOfficeUiTheme(), registerTeams();
  let hosts = /* @__PURE__ */ new Map(), refs = /* @__PURE__ */ new Map(), current = null, unsubscribe = () => {
  }, latest = options, destroyed = false, paint = (host, kind) => renderTeamsBlock(host, kind, current, latest), paintAll = () => {
    for (let [host, kind] of hosts) paint(host, kind);
  }, follow = (next, attempt) => {
    if (!(destroyed || next !== current))
      try {
        unsubscribe = next.subscribe(paintAll), paintAll();
      } catch (error) {
        if (attempt >= 50) throw error;
        setTimeout(() => follow(next, attempt + 1), 20);
      }
  }, blocks = {
    get source() {
      return current;
    },
    setSource(next) {
      destroyed || next === current || (unsubscribe(), unsubscribe = () => {
      }, current = next, next && follow(next, 0), paintAll());
    },
    mount(kind, host) {
      return destroyed ? () => {
      } : (hosts.set(host, kind), paint(host, kind), () => {
        hosts.get(host) === kind && (hosts.delete(host), render(nothing, host));
      });
    },
    ref(kind) {
      let ref = refs.get(kind);
      if (ref) return ref;
      let release = () => {
      }, last = null;
      return ref = (host) => {
        host !== last && (release(), release = () => {
        }, last = host, host && (release = blocks.mount(kind, host)));
      }, refs.set(kind, ref), ref;
    },
    update(next) {
      latest = next, paintAll();
    },
    destroy() {
      if (!destroyed) {
        unsubscribe();
        for (let host of hosts.keys()) render(nothing, host);
        hosts.clear(), destroyed = true;
      }
    }
  };
  return blocks.setSource(source), blocks;
}

export { TEAMS_BLOCKS, createTeamsBlocks, renderTeamsBlock };
