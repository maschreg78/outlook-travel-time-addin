/**
 * Reine Planungslogik für Reiseblöcke, ohne Abhängigkeit von Office.js oder Graph.
 * Dadurch vollständig mit Unit-Tests abgedeckt.
 */

export type TravelRole = "before" | "after";

export interface TimeRange {
  start: Date;
  end: Date;
}

export interface ExistingBlock extends TimeRange {
  id: string;
  role: TravelRole;
}

export interface DesiredDurations {
  /** Minuten vor dem Termin, 0 = kein Block. */
  before: number;
  /** Minuten nach dem Termin, 0 = kein Block. */
  after: number;
}

export type SyncOperation =
  | { kind: "create"; role: TravelRole; range: TimeRange }
  | { kind: "update"; id: string; role: TravelRole; range: TimeRange }
  | { kind: "delete"; id: string };

const MINUTE = 60_000;

export function computeBlockRange(role: TravelRole, parent: TimeRange, minutes: number): TimeRange {
  if (role === "before") {
    return { start: new Date(parent.start.getTime() - minutes * MINUTE), end: new Date(parent.start.getTime()) };
  }
  return { start: new Date(parent.end.getTime()), end: new Date(parent.end.getTime() + minutes * MINUTE) };
}

export function durationMinutes(range: TimeRange): number {
  return Math.round((range.end.getTime() - range.start.getTime()) / MINUTE);
}

function sameRange(a: TimeRange, b: TimeRange): boolean {
  return a.start.getTime() === b.start.getTime() && a.end.getTime() === b.end.getTime();
}

/**
 * Ermittelt, welche Blöcke angelegt, verschoben oder gelöscht werden müssen,
 * damit der Kalender den gewünschten Zustand hat. Doppelte Blöcke derselben Rolle
 * (z. B. nach einem Sync-Konflikt) werden bereinigt.
 */
export function planSync(parent: TimeRange, desired: DesiredDurations, existing: readonly ExistingBlock[]): SyncOperation[] {
  if (parent.end.getTime() < parent.start.getTime()) {
    throw new RangeError("Termin endet vor seinem Beginn.");
  }
  const ops: SyncOperation[] = [];
  for (const role of ["before", "after"] as const) {
    const minutes = desired[role];
    const [keep, ...duplicates] = existing.filter((b) => b.role === role);
    for (const dup of duplicates) ops.push({ kind: "delete", id: dup.id });

    if (minutes <= 0) {
      if (keep) ops.push({ kind: "delete", id: keep.id });
      continue;
    }
    const range = computeBlockRange(role, parent, minutes);
    if (!keep) ops.push({ kind: "create", role, range });
    else if (!sameRange(keep, range)) ops.push({ kind: "update", id: keep.id, role, range });
  }
  return ops;
}

/** Verschiebt vorhandene Blöcke mit dem Termin und behält ihre bisherige Länge bei. */
export function planReschedule(parent: TimeRange, existing: readonly ExistingBlock[]): SyncOperation[] {
  const first = (role: TravelRole) => existing.find((b) => b.role === role);
  const before = first("before");
  const after = first("after");
  return planSync(
    parent,
    { before: before ? durationMinutes(before) : 0, after: after ? durationMinutes(after) : 0 },
    existing,
  );
}

const MAX_SUBJECT = 255;

/**
 * Art des Blocks: Reisezeit (Anreise/Rückreise) oder Meeting-Puffer
 * (Setup vor und Nachbereitung nach einem Online-Meeting, z. B. Teams).
 */
export type BlockKind = "travel" | "meeting";

const PREFIX: Record<BlockKind, Record<TravelRole, string>> = {
  travel: { before: "Anreise", after: "Rückreise" },
  meeting: { before: "Vorbereitung", after: "Nachbereitung" },
};

export function blockSubject(role: TravelRole, parentSubject: string, kind: BlockKind = "travel"): string {
  const prefix = PREFIX[kind][role];
  const subject = parentSubject.trim();
  const full = subject ? `${prefix}: ${subject}` : prefix;
  return full.length > MAX_SUBJECT ? `${full.slice(0, MAX_SUBJECT - 1)}…` : full;
}
