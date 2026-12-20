import { describe, expect, it } from "vitest";
import { isTeamsMeeting, planMeetingPrep, type CalendarEventInfo } from "../../src/core/meetingPrep";
import { blockSubject } from "../../src/core/travelBlocks";

const at = (hhmm: string) => new Date(`2026-12-21T${hhmm}:00Z`);
const now = at("08:00");
const settings = { enabled: true, before: 5, after: 15 };

function event(overrides: Partial<CalendarEventInfo> = {}): CalendarEventInfo {
  return {
    id: "m1",
    subject: "Weekly",
    start: at("10:00"),
    end: at("10:30"),
    isAllDay: false,
    isCancelled: false,
    response: "accepted",
    showAs: "busy",
    isOnlineMeeting: true,
    onlineMeetingProvider: "teamsForBusiness",
    joinUrl: "https://teams.microsoft.com/l/meetup-join/abc",
    location: "Microsoft Teams-Besprechung",
    blockParentId: null,
    ...overrides,
  };
}

describe("isTeamsMeeting", () => {
  it("erkennt Teams über den Graph-Anbieter", () => {
    expect(isTeamsMeeting({ isOnlineMeeting: true, onlineMeetingProvider: "teamsForBusiness" })).toBe(true);
  });
  it("erkennt Teams über den Beitrittslink (auch Teams privat)", () => {
    expect(isTeamsMeeting({ joinUrl: "https://teams.live.com/meet/123" })).toBe(true);
    expect(isTeamsMeeting({ bodyText: "Beitreten: https://teams.microsoft.com/l/meetup-join/19%3a" })).toBe(true);
  });
  it("erkennt Teams über den Ort", () => {
    expect(isTeamsMeeting({ location: "Microsoft Teams Meeting" })).toBe(true);
  });
  it("ignoriert andere Termine", () => {
    expect(isTeamsMeeting({ isOnlineMeeting: false, location: "Raum 3.14", bodyText: "https://zoom.us/j/1" })).toBe(false);
    expect(isTeamsMeeting({ joinUrl: "https://evil.example/teams.microsoft.com/l/meetup-join/" })).toBe(false);
  });
});

describe("planMeetingPrep", () => {
  it("plant 5 Minuten davor und 15 Minuten danach", () => {
    const [plan] = planMeetingPrep([event()], settings, now);
    expect(plan?.ops).toEqual([
      { kind: "create", role: "before", range: { start: at("09:55"), end: at("10:00") } },
      { kind: "create", role: "after", range: { start: at("10:30"), end: at("10:45") } },
    ]);
  });

  it("tut nichts, wenn die Option aus ist", () => {
    expect(planMeetingPrep([event()], { ...settings, enabled: false }, now)).toEqual([]);
  });

  it("überspringt Meetings mit vorhandenen Blöcken und die Blöcke selbst", () => {
    const block = event({ id: "b1", subject: "Anreise: Weekly", isOnlineMeeting: false, blockParentId: "m1" });
    expect(planMeetingPrep([event(), block], settings, now)).toEqual([]);
  });

  it.each([
    ["abgesagt", { isCancelled: true }],
    ["abgelehnt", { response: "declined" }],
    ["ganztägig", { isAllDay: true }],
    ["als frei markiert", { showAs: "free" }],
    ["in der Vergangenheit", { start: at("07:00"), end: at("07:30") }],
    ["kein Teams", { isOnlineMeeting: false, onlineMeetingProvider: null, joinUrl: null, location: "Kantine" }],
  ] as const)("überspringt Meetings, die %s sind", (_label, overrides) => {
    expect(planMeetingPrep([event(overrides)], settings, now)).toEqual([]);
  });
});

describe("blockSubject für Meeting-Puffer", () => {
  it("benennt Setup- und Nachbereitungsblöcke", () => {
    expect(blockSubject("before", "Weekly", "meeting")).toBe("Vorbereitung: Weekly");
    expect(blockSubject("after", "Weekly", "meeting")).toBe("Nachbereitung: Weekly");
  });
});
