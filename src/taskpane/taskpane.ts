import { CATEGORY_SCOPES, isAuthConfigured } from "../config";
import {
  CATEGORY_COLORS,
  CATEGORY_SLOTS,
  categoriesFor,
  cleanCategoryName,
  isCategoryColor,
  planCategorySync,
  type CategorySettings,
} from "../core/categories";
import { formatDuration, parseDuration } from "../core/duration";
import { isTeamsMeeting, planMeetingPrep, type MeetingPrepSettings } from "../core/meetingPrep";
import { mapsRouteUrl, roundUpMinutes } from "../core/routing";
import { durationMinutes, planSync, type BlockKind, type DesiredDurations } from "../core/travelBlocks";
import { describeAuthError, getGraphToken, SignInRequiredError } from "../graph/auth";
import { CalendarClient } from "../graph/calendarClient";
import { getCurrentAppointment, saveComposeItem, type CurrentAppointment } from "../office/appointment";
import {
  loadCategories,
  loadDefaults,
  loadLastFrom,
  loadMeetingPrep,
  loadRoutingKey,
  saveCategories,
  saveDefaults,
  saveLastFrom,
  saveMeetingPrep,
  saveRoutingKey,
} from "../office/settings";
import { OpenRouteServiceProvider } from "../routing/openRouteService";

function el(id: string): HTMLElement {
  const found = document.getElementById(id);
  if (!found) throw new Error(`Element #${id} fehlt.`);
  return found;
}
const input = (id: string) => el(id) as HTMLInputElement;
const button = (id: string) => el(id) as HTMLButtonElement;

const blockCategories = (kind: BlockKind, role: "before" | "after") => categoriesFor(loadCategories(), kind, role);
/** Für Klicks des Nutzers: darf ein Anmeldefenster öffnen. */
const client = new CalendarClient({ getToken: () => getGraphToken({ interactive: true }), categories: blockCategories });
/** Beim Öffnen des Bereichs: nur still, damit kein Anmeldefenster ohne Klick aufgeht. */
const silentClient = new CalendarClient({
  getToken: () => getGraphToken({ interactive: false }),
  categories: blockCategories,
});
/** Nur für die Kategorienliste; fragt die Zusatzberechtigung erst beim Klick an. */
const categoryClient = new CalendarClient({
  getToken: () => getGraphToken({ interactive: true, scopes: CATEGORY_SCOPES }),
});
let currentAppointment: CurrentAppointment | undefined;
/** Reisezeit oder Meeting-Puffer: bestimmt die Betreffzeile neuer Blöcke. */
let currentKind: BlockKind = "travel";

const PREP_WINDOW_DAYS = 14;

const errorText = (err: unknown) => describeAuthError(err);

function setStatus(text: string, kind: "info" | "ok" | "error" = "info"): void {
  const status = el("status");
  status.textContent = text; // bewusst textContent: keine HTML-Injektion möglich
  status.className = kind === "info" ? "" : kind;
}

function setBusy(busy: boolean): void {
  const blocked = busy || !isAuthConfigured();
  for (const id of ["apply", "remove", "mp-run", "cat-create"]) button(id).disabled = blocked;
}

const INVALID = "Ungültige Eingabe, z. B. „30 min“ oder „1,5 h“.";

function readDurations(): DesiredDurations | null {
  const before = parseDuration(input("before").value);
  const after = parseDuration(input("after").value);
  el("before-hint").textContent = before === null ? INVALID : formatDuration(before);
  el("after-hint").textContent = after === null ? INVALID : formatDuration(after);
  return before === null || after === null ? null : { before, after };
}

function describe(appt: CurrentAppointment): string {
  const fmt = new Intl.DateTimeFormat("de-DE", { dateStyle: "medium", timeStyle: "short" });
  return `${appt.subject || "(ohne Betreff)"} · ${fmt.format(appt.start)}`;
}

/** Aktualisiert Karten-Link und Berechnen-Button anhand von Start, Terminort und Schlüssel. */
function refreshRouteUi(): void {
  const from = input("from").value.trim();
  const to = currentAppointment?.location.trim() ?? "";
  el("to-hint").textContent = to ? `Ziel: ${to}` : "Der Termin hat keinen Ort, daher keine Fahrzeit.";

  const link = el("maps-link") as HTMLAnchorElement;
  link.hidden = !(from && to);
  if (from && to) link.href = mapsRouteUrl(from, to);

  button("calc").hidden = !(from && to && loadRoutingKey());
}

async function onCalculate(): Promise<void> {
  const from = input("from").value.trim();
  const to = currentAppointment?.location.trim() ?? "";
  button("calc").disabled = true;
  el("route-result").textContent = "Wird berechnet …";
  try {
    const provider = new OpenRouteServiceProvider(loadRoutingKey());
    const route = await provider.estimate(from, to);
    const minutes = roundUpMinutes(route.durationMinutes);
    input("before").value = formatDuration(minutes);
    readDurations();
    el("route-result").textContent = `${route.distanceKm.toLocaleString("de-DE")} km, ca. ${formatDuration(minutes)} Fahrzeit (als „Vorher“ übernommen).`;
    el("route-attribution").textContent = route.attribution;
    await saveLastFrom(from);
  } catch (err) {
    el("route-result").textContent = errorText(err);
  } finally {
    button("calc").disabled = false;
  }
}

async function ensureSavedId(appt: CurrentAppointment): Promise<string> {
  if (appt.restId) return appt.restId;
  setStatus("Termin wird gespeichert …");
  return saveComposeItem();
}

async function sync(desired: DesiredDurations, kind: BlockKind = currentKind): Promise<void> {
  await syncWith(client, desired, kind);
}

async function syncWith(calendar: CalendarClient, desired: DesiredDurations, kind: BlockKind): Promise<void> {
  const appt = await getCurrentAppointment();
  if (appt.isRecurring) {
    throw new Error("Serientermine werden in dieser Version noch nicht unterstützt.");
  }
  const parentId = await ensureSavedId(appt);
  const existing = await calendar.listBlocks(parentId);
  const ops = planSync(appt, desired, existing);
  await calendar.applyPlan(parentId, appt.subject, ops, kind);
}

function readMeetingPrep(): MeetingPrepSettings | null {
  const before = parseDuration(input("mp-before").value);
  const after = parseDuration(input("mp-after").value);
  if (before === null || after === null) return null;
  return { enabled: input("mp-enabled").checked, before, after };
}

async function onSaveMeetingPrep(): Promise<void> {
  const settings = readMeetingPrep();
  if (!settings) {
    el("mp-result").textContent = INVALID;
    return;
  }
  try {
    await saveMeetingPrep(settings);
    el("mp-result").textContent = settings.enabled
      ? `Aktiv: ${formatDuration(settings.before)} davor, ${formatDuration(settings.after)} danach.`
      : "Ausgeschaltet.";
  } catch (err) {
    el("mp-result").textContent = errorText(err);
  }
}

/** Legt Puffer für alle kommenden Teams-Meetings ohne Blöcke an (ein Graph-Aufruf für die Übersicht). */
async function onRunMeetingPrep(): Promise<void> {
  const settings = readMeetingPrep();
  if (!settings) {
    el("mp-result").textContent = INVALID;
    return;
  }
  button("mp-run").disabled = true;
  el("mp-result").textContent = "Kalender wird geprüft …";
  try {
    const now = new Date();
    // Einen Tag zurück, damit auch Blöcke direkt vor Meetings am Fensteranfang erkannt werden.
    const events = await client.listCalendarView({
      start: new Date(now.getTime() - 24 * 3_600_000),
      end: new Date(now.getTime() + PREP_WINDOW_DAYS * 24 * 3_600_000),
    });
    const plans = planMeetingPrep(events, { ...settings, enabled: true }, now);
    for (const plan of plans) {
      await client.applyPlan(plan.parent.id, plan.parent.subject, plan.ops, "meeting");
    }
    el("mp-result").textContent = plans.length
      ? `${plans.length} Teams-Meeting(s) vorbereitet.`
      : "Keine Teams-Meetings ohne Puffer gefunden.";
  } catch (err) {
    el("mp-result").textContent = errorText(err);
  } finally {
    button("mp-run").disabled = false;
  }
}

/**
 * Ist die Teams-Option aktiv und hat dieses Teams-Meeting noch keine Blöcke,
 * werden die Puffer beim Öffnen des Bereichs sofort angelegt.
 */
async function applyMeetingPrepIfTeams(appt: CurrentAppointment, existingCount: number): Promise<void> {
  const settings = loadMeetingPrep();
  if (!settings.enabled || !appt.restId || appt.isRecurring || existingCount > 0) return;
  if (!isTeamsMeeting(await silentClient.getMeetingHints(appt.restId))) return;
  currentKind = "meeting";
  input("before").value = formatDuration(settings.before);
  input("after").value = formatDuration(settings.after);
  readDurations();
  await syncWith(silentClient, { before: settings.before, after: settings.after }, "meeting");
  setStatus("Teams-Meeting erkannt: Setup- und Nachbereitungszeit wurden geblockt.", "ok");
}

async function onApply(ev: Event): Promise<void> {
  ev.preventDefault();
  const desired = readDurations();
  if (!desired) {
    setStatus("Bitte die Eingaben prüfen.", "error");
    return;
  }
  setBusy(true);
  setStatus("Wird übernommen …");
  try {
    await sync(desired);
    if (input("remember").checked) await saveDefaults(desired);
    setStatus("Reiseblöcke sind aktuell.", "ok");
  } catch (err) {
    setStatus(errorText(err), "error");
  } finally {
    setBusy(false);
  }
}

async function onRemove(): Promise<void> {
  setBusy(true);
  setStatus("Blöcke werden entfernt …");
  try {
    await sync({ before: 0, after: 0 });
    setStatus("Reiseblöcke wurden entfernt.", "ok");
  } catch (err) {
    setStatus(errorText(err), "error");
  } finally {
    setBusy(false);
  }
}

function readCategories(): CategorySettings {
  const current = loadCategories();
  const next: CategorySettings = { ...current, enabled: input("cat-enabled").checked };
  for (const slot of CATEGORY_SLOTS) {
    const name = cleanCategoryName(input(`cat-${slot}-name`).value);
    const color = (el(`cat-${slot}-color`) as HTMLSelectElement).value;
    next[slot] = {
      name: name || current[slot].name,
      color: isCategoryColor(color) ? color : current[slot].color,
    };
  }
  return next;
}

function showCategories(settings: CategorySettings): void {
  input("cat-enabled").checked = settings.enabled;
  for (const slot of CATEGORY_SLOTS) {
    input(`cat-${slot}-name`).value = settings[slot].name;
    (el(`cat-${slot}-color`) as HTMLSelectElement).value = settings[slot].color;
  }
}

async function onSaveCategories(): Promise<void> {
  try {
    const settings = readCategories();
    await saveCategories(settings);
    showCategories(settings);
    el("cat-result").textContent = settings.enabled ? "Gespeichert." : "Gespeichert. Neue Blöcke bekommen keine Kategorie.";
  } catch (err) {
    el("cat-result").textContent = errorText(err);
  }
}

/** Legt fehlende Kategorien mit Farbe an und passt die Farbe vorhandener an. */
async function onCreateCategories(): Promise<void> {
  button("cat-create").disabled = true;
  el("cat-result").textContent = "Kategorien werden angelegt …";
  try {
    const settings = readCategories();
    await saveCategories(settings);
    showCategories(settings);
    const existing = await categoryClient.listMasterCategories();
    const ops = planCategorySync(
      existing,
      CATEGORY_SLOTS.map((slot) => settings[slot]),
    );
    for (const op of ops) {
      if (op.kind === "create") await categoryClient.createMasterCategory(op.displayName, op.color);
      else await categoryClient.recolorMasterCategory(op.id, op.color);
    }
    el("cat-result").textContent = ops.length
      ? `${ops.length} Kategorie(n) angelegt oder umgefärbt.`
      : "Alle Kategorien sind bereits vorhanden.";
  } catch (err) {
    el("cat-result").textContent = errorText(err);
  } finally {
    button("cat-create").disabled = !isAuthConfigured();
  }
}

async function onSaveKey(): Promise<void> {
  try {
    await saveRoutingKey(input("ors-key").value);
    setStatus(input("ors-key").value.trim() ? "Schlüssel gespeichert." : "Schlüssel entfernt.", "ok");
    refreshRouteUi();
  } catch (err) {
    setStatus(errorText(err), "error");
  }
}

async function loadExistingBlocks(appt: CurrentAppointment): Promise<number> {
  if (!appt.restId || appt.isRecurring) return 0;
  const existing = await silentClient.listBlocks(appt.restId);
  for (const block of existing) {
    input(block.role === "before" ? "before" : "after").value = formatDuration(durationMinutes(block));
  }
  readDurations();
  if (existing.length) setStatus("Vorhandene Blöcke geladen.");
  return existing.length;
}

async function init(): Promise<void> {
  const defaults = loadDefaults();
  input("before").value = formatDuration(defaults.before);
  input("after").value = formatDuration(defaults.after);
  input("from").value = loadLastFrom();
  input("ors-key").value = loadRoutingKey();
  const meetingPrep = loadMeetingPrep();
  input("mp-enabled").checked = meetingPrep.enabled;
  input("mp-before").value = formatDuration(meetingPrep.before);
  input("mp-after").value = formatDuration(meetingPrep.after);
  for (const slot of CATEGORY_SLOTS) {
    const select = el(`cat-${slot}-color`) as HTMLSelectElement;
    for (const [preset, label] of CATEGORY_COLORS) select.add(new Option(label, preset));
  }
  showCategories(loadCategories());

  input("before").addEventListener("input", readDurations);
  input("after").addEventListener("input", readDurations);
  input("from").addEventListener("input", refreshRouteUi);
  el("form").addEventListener("submit", (e) => void onApply(e));
  el("remove").addEventListener("click", () => void onRemove());
  el("calc").addEventListener("click", () => void onCalculate());
  el("save-key").addEventListener("click", () => void onSaveKey());
  el("mp-save").addEventListener("click", () => void onSaveMeetingPrep());
  el("mp-run").addEventListener("click", () => void onRunMeetingPrep());
  el("cat-save").addEventListener("click", () => void onSaveCategories());
  el("cat-create").addEventListener("click", () => void onCreateCategories());
  readDurations();

  try {
    currentAppointment = await getCurrentAppointment();
    el("appointment-info").textContent = describe(currentAppointment);
    refreshRouteUi();
    setBusy(false);
    if (!isAuthConfigured()) {
      setStatus("Noch keine App-Registrierung hinterlegt (src/config.ts). Siehe README.", "error");
      return;
    }
    const existingCount = await loadExistingBlocks(currentAppointment);
    await applyMeetingPrepIfTeams(currentAppointment, existingCount);
  } catch (err) {
    if (err instanceof SignInRequiredError) {
      // Erste Nutzung: Anmeldung und Zustimmung erst nach einem Klick, nicht ungefragt beim Öffnen.
      setStatus("Beim ersten „Übernehmen“ fragt Microsoft einmalig nach der Anmeldung und dem Kalenderzugriff.");
      return;
    }
    setStatus(errorText(err), "error");
  }
}

void Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) void init();
});
