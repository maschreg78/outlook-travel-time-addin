/**
 * Option "Teams-Meetings vorbereiten": vor jedem Teams-Meeting einen Setup-Block
 * (Standard 5 Min.) und danach einen Nachbereitungs-Block (Standard 15 Min.) anlegen.
 * Reine Logik ohne Office.js/Graph, vollständig testbar.
 */
import { planSync, type SyncOperation, type TimeRange } from "./travelBlocks";

export interface MeetingPrepSettings {
  enabled: boolean;
  /** Setup-Zeit vor dem Meeting in Minuten. */
  before: number;
  /** Nachbereitung nach dem Meeting in Minuten. */
  after: number;
}

export const DEFAULT_MEETING_PREP: MeetingPrepSettings = { enabled: false, before: 5, after: 15 };

export interface OnlineMeetingHints {
  isOnlineMeeting?: boolean | null;
  onlineMeetingProvider?: string | null;
  joinUrl?: string | null;
  location?: string | null;
  bodyText?: string | null;
}

const TEAMS_URL = /https:\/\/teams\.(microsoft|live)\.com\/(l\/meetup-join|meet)\//i;

/** Erkennt Teams-Meetings an Graph-Feldern oder, als Rückfall, am Einladungstext. */
export function isTeamsMeeting(hints: OnlineMeetingHints): boolean {
  const provider = hints.onlineMeetingProvider ?? "";
  if (hints.isOnlineMeeting && (provider === "teamsForBusiness" || provider === "skypeForConsumer")) return true;
  if (hints.joinUrl && TEAMS_URL.test(hints.joinUrl)) return true;
  if (hints.bodyText && TEAMS_URL.test(hints.bodyText)) return true;
  return /microsoft teams/i.test(hints.location ?? "");
}

export interface CalendarEventInfo extends TimeRange, OnlineMeetingHints {
  id: string;
  subject: string;
  isAllDay: boolean;
  isCancelled: boolean;
  /** "declined", "accepted", ... aus Graph `responseStatus.response`. */
  response: string;
  showAs: string;
  /** Gesetzt, wenn dieses Ereignis selbst ein Block des Add-ins ist: ID des zugehörigen Termins. */
  blockParentId: string | null;
}

export interface MeetingPrepPlan {
  parent: CalendarEventInfo;
  ops: SyncOperation[];
}

/**
 * Plant Setup- und Nachbereitungsblöcke für kommende Teams-Meetings, die noch keine Blöcke haben.
 * Bereits vorhandene Blöcke (Reise oder Meeting) werden nie überschrieben.
 */
export function planMeetingPrep(
  events: readonly CalendarEventInfo[],
  settings: MeetingPrepSettings,
  now: Date,
): MeetingPrepPlan[] {
  if (!settings.enabled || (settings.before <= 0 && settings.after <= 0)) return [];
  const covered = new Set(events.map((e) => e.blockParentId).filter((id): id is string => id !== null));
  return events
    .filter(
      (e) =>
        e.blockParentId === null &&
        !covered.has(e.id) &&
        !e.isAllDay &&
        !e.isCancelled &&
        e.response !== "declined" &&
        e.showAs !== "free" &&
        e.start.getTime() > now.getTime() &&
        isTeamsMeeting(e),
    )
    .map((parent) => ({ parent, ops: planSync(parent, { before: settings.before, after: settings.after }, []) }));
}
