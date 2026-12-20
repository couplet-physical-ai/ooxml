import { type TeamsClient, type TeamsClientOptions } from 'ooxml-core/teams';
export { type CallView, type TeamsClient, type TeamsClientOptions, type TeamsState, type ChannelView, type PersonView, type ChatView, type ContactView, type MeetingView, type Meeting, type MeetingFormInput, type FileEntry, type SearchHit, } from 'ooxml-core/teams';
/** `createTeamsClient` with the browser's safe localStorage wired in for offline snapshots. */
export declare function createTeams(options: TeamsClientOptions): TeamsClient;
