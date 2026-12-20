import { describe, expect, it } from "vitest";
import {
  blockSubject,
  computeBlockRange,
  planReschedule,
  planSync,
  type ExistingBlock,
  type TimeRange,
} from "../../src/core/travelBlocks";

const at = (hhmm: string) => new Date(`2026-12-21T${hhmm}:00Z`);
const meeting: TimeRange = { start: at("10:00"), end: at("11:00") };

describe("computeBlockRange", () => {
  it("legt den Block vorher direkt vor den Termin", () => {
    expect(computeBlockRange("before", meeting, 30)).toEqual({ start: at("09:30"), end: at("10:00") });
  });
  it("legt den Block nachher direkt hinter den Termin", () => {
    expect(computeBlockRange("after", meeting, 45)).toEqual({ start: at("11:00"), end: at("11:45") });
  });
});

describe("planSync", () => {
  it("legt fehlende Blöcke an", () => {
    expect(planSync(meeting, { before: 30, after: 15 }, [])).toEqual([
      { kind: "create", role: "before", range: { start: at("09:30"), end: at("10:00") } },
      { kind: "create", role: "after", range: { start: at("11:00"), end: at("11:15") } },
    ]);
  });

  it("tut nichts, wenn alles passt", () => {
    const existing: ExistingBlock[] = [{ id: "a", role: "before", start: at("09:30"), end: at("10:00") }];
    expect(planSync(meeting, { before: 30, after: 0 }, existing)).toEqual([]);
  });

  it("verschiebt abweichende und löscht nicht mehr gewünschte Blöcke", () => {
    const existing: ExistingBlock[] = [
      { id: "a", role: "before", start: at("09:00"), end: at("10:00") },
      { id: "b", role: "after", start: at("11:00"), end: at("11:30") },
    ];
    expect(planSync(meeting, { before: 30, after: 0 }, existing)).toEqual([
      { kind: "update", id: "a", role: "before", range: { start: at("09:30"), end: at("10:00") } },
      { kind: "delete", id: "b" },
    ]);
  });

  it("räumt doppelte Blöcke derselben Rolle auf", () => {
    const existing: ExistingBlock[] = [
      { id: "a", role: "before", start: at("09:30"), end: at("10:00") },
      { id: "dup", role: "before", start: at("09:30"), end: at("10:00") },
    ];
    expect(planSync(meeting, { before: 30, after: 0 }, existing)).toEqual([{ kind: "delete", id: "dup" }]);
  });

  it("lehnt Termine mit Ende vor Beginn ab", () => {
    expect(() => planSync({ start: at("11:00"), end: at("10:00") }, { before: 10, after: 0 }, [])).toThrow(RangeError);
  });
});

describe("planReschedule", () => {
  it("verschiebt Blöcke mit dem Termin und behält ihre Länge", () => {
    const existing: ExistingBlock[] = [
      { id: "a", role: "before", start: at("09:15"), end: at("10:00") },
      { id: "b", role: "after", start: at("11:00"), end: at("11:20") },
    ];
    const moved: TimeRange = { start: at("14:00"), end: at("15:30") };
    expect(planReschedule(moved, existing)).toEqual([
      { kind: "update", id: "a", role: "before", range: { start: at("13:15"), end: at("14:00") } },
      { kind: "update", id: "b", role: "after", range: { start: at("15:30"), end: at("15:50") } },
    ]);
  });
});

describe("blockSubject", () => {
  it("benennt Blöcke nach Rolle und Termin", () => {
    expect(blockSubject("before", " Kunde München ")).toBe("Anreise: Kunde München");
    expect(blockSubject("after", "")).toBe("Rückreise");
  });
  it("kürzt überlange Betreffzeilen", () => {
    expect(blockSubject("before", "x".repeat(400))).toHaveLength(255);
  });
});
