/**
 * Kapselt den Zugriff auf den aktuell geöffneten Termin über Office.js,
 * einheitlich für Lese- und Bearbeitungsmodus.
 */
import type { TimeRange } from "../core/travelBlocks";

export interface CurrentAppointment extends TimeRange {
  /** REST/Graph-ID des Termins, `null` wenn der Termin noch nie gespeichert wurde. */
  restId: string | null;
  subject: string;
  location: string;
  isRecurring: boolean;
  isCompose: boolean;
}

function asPromise<T>(call: (cb: (r: Office.AsyncResult<T>) => void) => void): Promise<T> {
  return new Promise((resolve, reject) => {
    call((r) => {
      if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
      else reject(new Error(r.error?.message ?? "Office.js-Aufruf fehlgeschlagen."));
    });
  });
}

/** Wandelt eine EWS-Item-ID in eine REST/Graph-ID um (auf Mobilgeräten ist sie das schon). */
export function toRestId(itemId: string): string {
  const host = Office.context.mailbox.diagnostics.hostName;
  if (host === "OutlookIOS" || host === "OutlookAndroid") return itemId;
  return Office.context.mailbox.convertToRestId(itemId, Office.MailboxEnums.RestVersion.v2_0);
}

function isComposeItem(item: unknown): item is Office.AppointmentCompose {
  return typeof (item as Office.AppointmentCompose).start?.getAsync === "function";
}

/** Liest die ID des Termins im Bearbeitungsmodus; `null` wenn noch nicht gespeichert. */
export async function getComposeItemId(item: Office.AppointmentCompose): Promise<string | null> {
  try {
    const id = await asPromise<string>((cb) => item.getItemIdAsync(cb));
    return id ? toRestId(id) : null;
  } catch {
    return null;
  }
}

export async function getCurrentAppointment(): Promise<CurrentAppointment> {
  const item = Office.context.mailbox.item;
  if (!item || String(item.itemType) !== "appointment") {
    throw new Error("Bitte einen Kalendertermin öffnen.");
  }

  if (isComposeItem(item)) {
    const [start, end, subject, location, recurrence, restId] = await Promise.all([
      asPromise<Date>((cb) => item.start.getAsync(cb)),
      asPromise<Date>((cb) => item.end.getAsync(cb)),
      asPromise<string>((cb) => item.subject.getAsync(cb)),
      asPromise<string>((cb) => item.location.getAsync(cb)),
      asPromise<Office.Recurrence | null>((cb) => item.recurrence.getAsync(cb)),
      getComposeItemId(item),
    ]);
    return { start, end, subject, location, restId, isRecurring: recurrence !== null && recurrence.recurrenceType !== null, isCompose: true };
  }

  const read = item as Office.AppointmentRead;
  return {
    start: read.start,
    end: read.end,
    subject: read.subject ?? "",
    location: read.location ?? "",
    restId: read.itemId ? toRestId(read.itemId) : null,
    isRecurring: read.recurrence != null,
    isCompose: false,
  };
}

/** Speichert einen neuen Termin, damit er eine ID bekommt (Bearbeitungsmodus). */
export async function saveComposeItem(): Promise<string> {
  const item = Office.context.mailbox.item;
  if (!item || !isComposeItem(item)) throw new Error("Kein Termin im Bearbeitungsmodus.");
  const id = await asPromise<string>((cb) => item.saveAsync(cb));
  return toRestId(id);
}
