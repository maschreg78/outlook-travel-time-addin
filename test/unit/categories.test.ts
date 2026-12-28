import { describe, expect, it } from "vitest";
import {
  categoriesFor,
  cleanCategoryName,
  DEFAULT_CATEGORIES,
  planCategorySync,
  sanitizeCategories,
  slotFor,
} from "../../src/core/categories";

describe("slotFor", () => {
  it("ordnet Reiseblöcke und Teams-Puffer zu", () => {
    expect(slotFor("travel", "before")).toBe("travel");
    expect(slotFor("travel", "after")).toBe("travel");
    expect(slotFor("meeting", "before")).toBe("prep");
    expect(slotFor("meeting", "after")).toBe("followUp");
  });
});

describe("categoriesFor", () => {
  it("liefert den Namen der passenden Kategorie", () => {
    expect(categoriesFor(DEFAULT_CATEGORIES, "meeting", "after")).toEqual(["Teams-Nachbereitung"]);
  });
  it("liefert nichts, wenn die Option aus ist", () => {
    expect(categoriesFor({ ...DEFAULT_CATEGORIES, enabled: false }, "travel", "before")).toEqual([]);
  });
});

describe("sanitizeCategories", () => {
  it("füllt fehlende oder ungültige Werte mit Standards", () => {
    expect(sanitizeCategories(null)).toEqual(DEFAULT_CATEGORIES);
    const s = sanitizeCategories({ enabled: false, travel: { name: "  Fahrt ", color: "preset99" } });
    expect(s.enabled).toBe(false);
    expect(s.travel).toEqual({ name: "Fahrt", color: DEFAULT_CATEGORIES.travel.color });
  });
  it("entfernt Trennzeichen aus Namen", () => {
    expect(cleanCategoryName("Reise, Zeit;x")).toBe("Reise Zeit x");
  });
});

describe("planCategorySync", () => {
  it("legt fehlende an, färbt abweichende um und fasst Dubletten zusammen", () => {
    const ops = planCategorySync(
      [
        { id: "1", displayName: "reisezeit", color: "preset0" },
        { id: "2", displayName: "Teams-Vorbereitung", color: "preset4" },
      ],
      [
        { name: "Reisezeit", color: "preset7" },
        { name: "Teams-Vorbereitung", color: "preset4" },
        { name: "Neu", color: "preset1" },
        { name: "neu", color: "preset2" },
      ],
    );
    expect(ops).toEqual([
      { kind: "recolor", id: "1", displayName: "reisezeit", color: "preset7" },
      { kind: "create", displayName: "Neu", color: "preset1" },
    ]);
  });
});
