import { describe, expect, it } from "vitest";
import { formatDuration, MAX_DURATION_MINUTES, parseDuration } from "../../src/core/duration";

describe("parseDuration", () => {
  it.each([
    ["", 0],
    ["keine", 0],
    ["0", 0],
    ["30", 30],
    ["30 m", 30],
    ["30min", 30],
    ["45 Minuten", 45],
    ["1 h", 60],
    ["1,5 h", 90],
    ["1.5 Std", 90],
    ["2 Std.", 120],
    ["1 h 15 min", 75],
    ["1h30", 90],
    ["1 d", 1440],
    ["1 Tag", 1440],
    ["  20 MIN  ", 20],
  ])("%j -> %i Minuten", (input, expected) => {
    expect(parseDuration(input)).toBe(expected);
  });

  it.each(["abc", "-5", "30 parsec", "h", "1,5,5 h", "30 m x"])("lehnt %j ab", (input) => {
    expect(parseDuration(input)).toBeNull();
  });

  it("lehnt Dauern über dem Maximum ab", () => {
    expect(parseDuration(`${MAX_DURATION_MINUTES + 1}`)).toBeNull();
    expect(parseDuration("7 d")).toBe(MAX_DURATION_MINUTES);
  });
});

describe("formatDuration", () => {
  it.each([
    [0, "keine"],
    [15, "15 Min."],
    [60, "1 Std."],
    [90, "1 Std. 30 Min."],
    [1440, "1 Tag"],
    [2 * 1440 + 60, "2 Tage 1 Std."],
  ])("%i -> %j", (minutes, expected) => {
    expect(formatDuration(minutes)).toBe(expected);
  });

  it("ist mit parseDuration umkehrbar", () => {
    for (const m of [5, 30, 75, 90, 1440, 1530]) {
      expect(parseDuration(formatDuration(m))).toBe(m);
    }
  });
});
