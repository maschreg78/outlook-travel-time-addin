/**
 * Nutzereinstellungen in den Roaming-Einstellungen des Postfachs.
 * Sie liegen beim Nutzer in Microsoft 365, nicht auf einem Server des Herausgebers.
 */
import { sanitizeCategories, type CategorySettings } from "../core/categories";
import { DEFAULT_MEETING_PREP, type MeetingPrepSettings } from "../core/meetingPrep";
import type { DesiredDurations } from "../core/travelBlocks";

const KEY_DEFAULTS = "defaultDurations";
const KEY_ORS = "openRouteServiceKey";
const KEY_LAST_FROM = "lastFromLocation";
const KEY_MEETING_PREP = "meetingPrep";
const KEY_CATEGORIES = "categories";
const FALLBACK: DesiredDurations = { before: 30, after: 30 };

function sanitize(value: unknown): DesiredDurations {
  const v = value as Partial<DesiredDurations> | null;
  const ok = (n: unknown): n is number => typeof n === "number" && Number.isFinite(n) && n >= 0;
  return v && ok(v.before) && ok(v.after) ? { before: v.before, after: v.after } : FALLBACK;
}

function readString(key: string): string {
  const v: unknown = Office.context.roamingSettings.get(key);
  return typeof v === "string" ? v : "";
}

function persist(): Promise<void> {
  return new Promise((resolve, reject) => {
    Office.context.roamingSettings.saveAsync((r) => {
      if (r.status === Office.AsyncResultStatus.Succeeded) resolve();
      else reject(new Error(r.error.message));
    });
  });
}

export function loadDefaults(): DesiredDurations {
  return sanitize(Office.context.roamingSettings.get(KEY_DEFAULTS));
}

export function saveDefaults(durations: DesiredDurations): Promise<void> {
  Office.context.roamingSettings.set(KEY_DEFAULTS, sanitize(durations));
  return persist();
}

export function loadRoutingKey(): string {
  return readString(KEY_ORS);
}

/** Leerer Wert entfernt den Schlüssel. */
export function saveRoutingKey(key: string): Promise<void> {
  const trimmed = key.trim();
  if (trimmed) Office.context.roamingSettings.set(KEY_ORS, trimmed);
  else Office.context.roamingSettings.remove(KEY_ORS);
  return persist();
}

export function loadLastFrom(): string {
  return readString(KEY_LAST_FROM);
}

export function saveLastFrom(location: string): Promise<void> {
  Office.context.roamingSettings.set(KEY_LAST_FROM, location.trim().slice(0, 500));
  return persist();
}

export function loadMeetingPrep(): MeetingPrepSettings {
  const v = Office.context.roamingSettings.get(KEY_MEETING_PREP) as Partial<MeetingPrepSettings> | null;
  const minutes = (n: unknown, fallback: number) =>
    typeof n === "number" && Number.isFinite(n) && n >= 0 && n <= 240 ? n : fallback;
  return {
    enabled: v?.enabled === true,
    before: minutes(v?.before, DEFAULT_MEETING_PREP.before),
    after: minutes(v?.after, DEFAULT_MEETING_PREP.after),
  };
}

export function saveMeetingPrep(settings: MeetingPrepSettings): Promise<void> {
  Office.context.roamingSettings.set(KEY_MEETING_PREP, { ...settings });
  return persist();
}

export function loadCategories(): CategorySettings {
  return sanitizeCategories(Office.context.roamingSettings.get(KEY_CATEGORIES));
}

export function saveCategories(settings: CategorySettings): Promise<void> {
  Office.context.roamingSettings.set(KEY_CATEGORIES, sanitizeCategories(settings));
  return persist();
}
