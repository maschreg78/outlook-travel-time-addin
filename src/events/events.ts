/**
 * Event-basierte Aktivierung: Ändert der Nutzer Datum oder Uhrzeit eines Termins im
 * Bearbeitungsfenster, werden vorhandene Blöcke mitverschoben. Ist die Teams-Option aktiv und
 * hat ein gespeichertes Teams-Meeting noch keine Blöcke, werden Setup- und Nachbereitungszeit angelegt.
 *
 * Hinweise:
 * - Im klassischen Outlook läuft dieser Code in einer JavaScript-only-Runtime
 *   (kein DOM, kein localStorage). Office.onReady() wird dort nicht ausgeführt.
 * - Verschieben per Drag & Drop im Kalender löst das Ereignis laut Microsoft NICHT aus.
 * - Niemals UI öffnen: Anmelde-Popups sind in Event-Handlern blockiert.
 */
import { isAuthConfigured } from "../config";
import { isTeamsMeeting, type MeetingPrepSettings } from "../core/meetingPrep";
import { planReschedule, planSync, type TimeRange } from "../core/travelBlocks";
import { getGraphToken } from "../graph/auth";
import { CalendarClient } from "../graph/calendarClient";
import { getComposeItemId } from "../office/appointment";
import { categoriesFor } from "../core/categories";
import { loadCategories, loadMeetingPrep } from "../office/settings";

const client = new CalendarClient({
  getToken: () => getGraphToken({ interactive: false }),
  categories: (kind, role) => categoriesFor(loadCategories(), kind, role),
});

function getSubject(item: Office.AppointmentCompose): Promise<string> {
  return new Promise((resolve) => {
    item.subject.getAsync((r) => {
      resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : "");
    });
  });
}

async function addMeetingPrep(parentId: string, parent: TimeRange, settings: MeetingPrepSettings, subject: string) {
  if (!settings.enabled) return;
  if (!isTeamsMeeting(await client.getMeetingHints(parentId))) return;
  await client.applyPlan(parentId, subject, planSync(parent, settings, []), "meeting");
}

async function handleTimeChange(parent: TimeRange): Promise<void> {
  const item = Office.context.mailbox.item as Office.AppointmentCompose | undefined;
  if (!item || !isAuthConfigured()) return;

  const parentId = await getComposeItemId(item);
  if (!parentId) return; // Neuer, ungespeicherter Termin: es kann noch keine Blöcke geben.

  const [existing, subject] = await Promise.all([client.listBlocks(parentId), getSubject(item)]);
  if (existing.length) {
    await client.applyPlan(parentId, subject, planReschedule(parent, existing));
  } else {
    await addMeetingPrep(parentId, parent, loadMeetingPrep(), subject);
  }
}

async function onAppointmentTimeChanged(event: Office.AddinCommands.Event & Office.AppointmentTimeChangedEventArgs): Promise<void> {
  try {
    await handleTimeChange({ start: new Date(event.start), end: new Date(event.end) });
  } catch (err) {
    // Fehler dürfen den Nutzer nicht blockieren; Details nur in der Konsole.
    console.error("Travel Time: Blöcke konnten nicht aktualisiert werden.", err);
  } finally {
    event.completed();
  }
}

void Office.onReady();
Office.actions.associate("onAppointmentTimeChanged", (event: Office.AddinCommands.Event & Office.AppointmentTimeChangedEventArgs) => {
  void onAppointmentTimeChanged(event);
});
