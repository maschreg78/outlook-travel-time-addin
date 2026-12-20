/**
 * Parsen und Formatieren von Zeitdauern, wie sie Nutzer in das Add-in eingeben.
 *
 * Erlaubte Eingaben (Groß-/Kleinschreibung egal, Komma oder Punkt als Dezimaltrenner):
 *   "30"            -> 30 Minuten (ohne Einheit = Minuten)
 *   "30 m", "30min" -> 30 Minuten
 *   "1,5 h", "1.5 Std" -> 90 Minuten
 *   "1 h 15 min"    -> 75 Minuten
 *   "1 d", "1 Tag"  -> 1440 Minuten
 *   "", "0", "keine" -> 0 (kein Block)
 */

export const MAX_DURATION_MINUTES = 7 * 24 * 60;

const UNIT_MINUTES: Record<string, number> = {
  m: 1,
  min: 1,
  mins: 1,
  minute: 1,
  minuten: 1,
  minutes: 1,
  h: 60,
  std: 60,
  stunde: 60,
  stunden: 60,
  hour: 60,
  hours: 60,
  d: 1440,
  t: 1440,
  tag: 1440,
  tage: 1440,
  day: 1440,
  days: 1440,
};

const TOKEN = /(\d+(?:[.,]\d+)?)\s*([a-zäöü]+\.?)?/gy;

/** Gibt die Dauer in ganzen Minuten zurück oder `null`, wenn die Eingabe ungültig ist. */
export function parseDuration(input: string): number | null {
  const text = input.trim().toLowerCase();
  if (text === "" || text === "keine" || text === "none") return 0;

  let total = 0;
  let pos = 0;
  let matched = false;
  while (pos < text.length) {
    while (text[pos] === " ") pos++;
    if (pos >= text.length) break;
    TOKEN.lastIndex = pos;
    const m = TOKEN.exec(text);
    if (!m) return null;
    const value = Number((m[1] ?? "").replace(",", "."));
    const unitRaw = (m[2] ?? "").replace(/\.$/, "");
    const factor = unitRaw === "" ? 1 : UNIT_MINUTES[unitRaw];
    if (factor === undefined || !Number.isFinite(value)) return null;
    total += value * factor;
    pos = TOKEN.lastIndex;
    matched = true;
  }
  if (!matched) return null;

  const minutes = Math.round(total);
  if (minutes < 0 || minutes > MAX_DURATION_MINUTES) return null;
  return minutes;
}

/** Formatiert Minuten menschenlesbar auf Deutsch, z. B. 90 -> "1 Std. 30 Min.". */
export function formatDuration(minutes: number): string {
  if (!Number.isFinite(minutes) || minutes <= 0) return "keine";
  const days = Math.floor(minutes / 1440);
  const hours = Math.floor((minutes % 1440) / 60);
  const mins = Math.round(minutes % 60);
  const parts: string[] = [];
  if (days) parts.push(`${days} ${days === 1 ? "Tag" : "Tage"}`);
  if (hours) parts.push(`${hours} Std.`);
  if (mins) parts.push(`${mins} Min.`);
  return parts.join(" ");
}
