/**
 * Outlook-Kategorien für die angelegten Blöcke, damit sie im Kalender farbig erscheinen.
 * Die Zuordnung zum Block braucht nur Calendars.ReadWrite. Nur das Anlegen der farbigen
 * Kategorie in der Kategorienliste des Postfachs braucht zusätzlich MailboxSettings.ReadWrite.
 */
import type { BlockKind, TravelRole } from "./travelBlocks";

export type CategorySlot = "travel" | "prep" | "followUp";
export const CATEGORY_SLOTS: readonly CategorySlot[] = ["travel", "prep", "followUp"];

/** Die 25 Farbvorgaben von Outlook (Graph: categoryColor). */
export const CATEGORY_COLORS = [
  ["preset0", "Rot"],
  ["preset1", "Orange"],
  ["preset2", "Braun"],
  ["preset3", "Gelb"],
  ["preset4", "Grün"],
  ["preset5", "Türkis"],
  ["preset6", "Oliv"],
  ["preset7", "Blau"],
  ["preset8", "Lila"],
  ["preset9", "Cranberry"],
  ["preset10", "Stahl"],
  ["preset11", "Dunkler Stahl"],
  ["preset12", "Grau"],
  ["preset13", "Dunkelgrau"],
  ["preset14", "Schwarz"],
  ["preset15", "Dunkelrot"],
  ["preset16", "Dunkelorange"],
  ["preset17", "Dunkelbraun"],
  ["preset18", "Dunkelgelb"],
  ["preset19", "Dunkelgrün"],
  ["preset20", "Dunkeltürkis"],
  ["preset21", "Dunkeloliv"],
  ["preset22", "Dunkelblau"],
  ["preset23", "Dunkellila"],
  ["preset24", "Dunkle Cranberry"],
] as const;

export type CategoryColor = (typeof CATEGORY_COLORS)[number][0];

export interface CategoryDef {
  name: string;
  color: CategoryColor;
}

export interface CategorySettings {
  enabled: boolean;
  travel: CategoryDef;
  prep: CategoryDef;
  followUp: CategoryDef;
}

export const DEFAULT_CATEGORIES: CategorySettings = {
  enabled: true,
  travel: { name: "Reisezeit", color: "preset7" },
  prep: { name: "Teams-Vorbereitung", color: "preset4" },
  followUp: { name: "Teams-Nachbereitung", color: "preset1" },
};

export function isCategoryColor(value: unknown): value is CategoryColor {
  return typeof value === "string" && CATEGORY_COLORS.some(([preset]) => preset === value);
}

/** Kommas und Semikolons trennen in Outlook Kategorien und sind daher im Namen nicht erlaubt. */
export function cleanCategoryName(value: unknown): string {
  return typeof value === "string" ? value.replace(/[,;]/g, " ").replace(/\s+/g, " ").trim().slice(0, 100) : "";
}

export function sanitizeCategories(value: unknown): CategorySettings {
  const v = (value ?? {}) as Partial<Record<keyof CategorySettings, unknown>>;
  const def = (slot: CategorySlot): CategoryDef => {
    const raw = (v[slot] ?? {}) as Partial<Record<keyof CategoryDef, unknown>>;
    const name = cleanCategoryName(raw.name);
    return {
      name: name || DEFAULT_CATEGORIES[slot].name,
      color: isCategoryColor(raw.color) ? raw.color : DEFAULT_CATEGORIES[slot].color,
    };
  };
  return {
    enabled: typeof v.enabled === "boolean" ? v.enabled : DEFAULT_CATEGORIES.enabled,
    travel: def("travel"),
    prep: def("prep"),
    followUp: def("followUp"),
  };
}

export function slotFor(kind: BlockKind, role: TravelRole): CategorySlot {
  if (kind === "travel") return "travel";
  return role === "before" ? "prep" : "followUp";
}

/** Kategorien, die ein neuer oder geänderter Block bekommt. Leer, wenn die Option aus ist. */
export function categoriesFor(settings: CategorySettings, kind: BlockKind, role: TravelRole): string[] {
  return settings.enabled ? [settings[slotFor(kind, role)].name] : [];
}

export interface MasterCategory {
  id: string;
  displayName: string;
  color: string;
}

export type CategoryOperation =
  | { kind: "create"; displayName: string; color: CategoryColor }
  | { kind: "recolor"; id: string; displayName: string; color: CategoryColor };

/**
 * Vergleicht die gewünschten Kategorien mit der Kategorienliste des Postfachs.
 * Outlook vergleicht Namen ohne Groß-/Kleinschreibung; doppelte Wünsche werden zusammengefasst.
 */
export function planCategorySync(existing: readonly MasterCategory[], wanted: readonly CategoryDef[]): CategoryOperation[] {
  const ops: CategoryOperation[] = [];
  const seen = new Set<string>();
  for (const def of wanted) {
    const key = def.name.toLowerCase();
    if (!def.name || seen.has(key)) continue;
    seen.add(key);
    const match = existing.find((c) => c.displayName.toLowerCase() === key);
    if (!match) ops.push({ kind: "create", displayName: def.name, color: def.color });
    else if (match.color !== def.color) ops.push({ kind: "recolor", id: match.id, displayName: match.displayName, color: def.color });
  }
  return ops;
}
