/**
 * Schlanker Microsoft-Graph-Client für die Reiseblöcke.
 * `fetch` und die Token-Beschaffung werden injiziert, damit der Client ohne Netzwerk testbar ist.
 */
import type { Event as GraphEvent } from "@microsoft/microsoft-graph-types";
import { EXTENDED_PROPERTY_NAMESPACE, GRAPH_BASE_URL } from "../config";
import type { CategoryColor, MasterCategory } from "../core/categories";
import type { CalendarEventInfo, OnlineMeetingHints } from "../core/meetingPrep";
import type { BlockKind, ExistingBlock, SyncOperation, TimeRange, TravelRole } from "../core/travelBlocks";
import { blockSubject } from "../core/travelBlocks";

export const PROP_PARENT_ID = `String ${EXTENDED_PROPERTY_NAMESPACE} Name TravelTime.ParentId`;
export const PROP_ROLE = `String ${EXTENDED_PROPERTY_NAMESPACE} Name TravelTime.Role`;
export const PROP_KIND = `String ${EXTENDED_PROPERTY_NAMESPACE} Name TravelTime.Kind`;

const MEETING_FIELDS = "isOnlineMeeting,onlineMeetingProvider,onlineMeeting,location";

export type TokenProvider = () => Promise<string>;
export type FetchLike = (input: string, init?: RequestInit) => Promise<Response>;

export class GraphError extends Error {
  constructor(
    message: string,
    readonly status: number,
    readonly code?: string,
  ) {
    super(message);
    this.name = "GraphError";
  }
}

/** OData-Stringliteral: einfache Anführungszeichen werden verdoppelt. */
export function odataString(value: string): string {
  return `'${value.replace(/'/g, "''")}'`;
}

function toGraphDateTime(date: Date) {
  // Graph erwartet Ortszeit ohne Offset plus Zeitzone; wir arbeiten durchgehend in UTC.
  return { dateTime: date.toISOString().replace("Z", ""), timeZone: "UTC" };
}

function fromGraphDateTime(value: { dateTime?: string | null } | null | undefined): Date {
  const raw = value?.dateTime;
  if (!raw) throw new GraphError("Antwort von Graph ohne Datum.", 0);
  return new Date(/[zZ]|[+-]\d\d:\d\d$/.test(raw) ? raw : `${raw}Z`);
}

function isRole(value: unknown): value is TravelRole {
  return value === "before" || value === "after";
}

export interface CalendarClientOptions {
  getToken: TokenProvider;
  fetch?: FetchLike;
  baseUrl?: string;
  /** Wartezeit-Funktion, in Tests ersetzbar. */
  sleep?: (ms: number) => Promise<void>;
  /** Outlook-Kategorien für einen Block; ohne Angabe bleiben die Kategorien unberührt. */
  categories?: (kind: BlockKind, role: TravelRole) => string[];
}

export class CalendarClient {
  private readonly fetchImpl: FetchLike;
  private readonly baseUrl: string;
  private readonly sleep: (ms: number) => Promise<void>;

  constructor(private readonly options: CalendarClientOptions) {
    this.fetchImpl = options.fetch ?? ((input, init) => fetch(input, init));
    this.baseUrl = options.baseUrl ?? GRAPH_BASE_URL;
    this.sleep = options.sleep ?? ((ms) => new Promise((resolve) => setTimeout(resolve, ms)));
  }

  /** Findet alle Reiseblöcke, die zu einem Termin (REST-ID) gehören. */
  async listBlocks(parentId: string): Promise<ExistingBlock[]> {
    const filter = `singleValueExtendedProperties/any(ep: ep/id eq ${odataString(PROP_PARENT_ID)} and ep/value eq ${odataString(parentId)})`;
    const expand = `singleValueExtendedProperties($filter=id eq ${odataString(PROP_ROLE)})`;
    const query = new URLSearchParams({ $filter: filter, $expand: expand, $select: "id,start,end", $top: "50" });
    const body = await this.request<{ value: GraphEvent[] }>("GET", `/me/events?${query.toString()}`);

    const blocks: ExistingBlock[] = [];
    for (const ev of body.value) {
      const role = ev.singleValueExtendedProperties?.find((p) => p.id?.toLowerCase() === PROP_ROLE.toLowerCase())?.value;
      if (!ev.id || !isRole(role)) continue;
      blocks.push({ id: ev.id, role, start: fromGraphDateTime(ev.start), end: fromGraphDateTime(ev.end) });
    }
    return blocks;
  }

  /** Liest die Online-Meeting-Angaben eines Termins (für die Teams-Erkennung). */
  async getMeetingHints(eventId: string): Promise<OnlineMeetingHints> {
    const ev = await this.request<GraphEvent>("GET", `/me/events/${encodeURIComponent(eventId)}?$select=${MEETING_FIELDS}`);
    return {
      isOnlineMeeting: ev.isOnlineMeeting ?? null,
      onlineMeetingProvider: ev.onlineMeetingProvider ?? null,
      joinUrl: ev.onlineMeeting?.joinUrl ?? null,
      location: ev.location?.displayName ?? null,
    };
  }

  /**
   * Alle Kalendereinträge im Zeitraum (Serien bereits in Einzeltermine aufgelöst).
   * Eigene Blöcke werden über `blockParentId` erkannt, damit nichts doppelt angelegt wird.
   */
  async listCalendarView(range: TimeRange, maxPages = 5): Promise<CalendarEventInfo[]> {
    const query = new URLSearchParams({
      startDateTime: range.start.toISOString(),
      endDateTime: range.end.toISOString(),
      $select: `id,subject,start,end,isAllDay,isCancelled,showAs,responseStatus,${MEETING_FIELDS}`,
      $expand: `singleValueExtendedProperties($filter=id eq ${odataString(PROP_PARENT_ID)})`,
      $orderby: "start/dateTime",
      $top: "100",
    });
    const result: CalendarEventInfo[] = [];
    let next: string | undefined = `/me/calendarView?${query.toString()}`;
    for (let page = 0; next && page < maxPages; page++) {
      const body: { value: GraphEvent[]; "@odata.nextLink"?: string } = await this.request("GET", next);
      for (const ev of body.value) {
        if (!ev.id) continue;
        const parentProp = ev.singleValueExtendedProperties?.find((p) => p.id?.toLowerCase() === PROP_PARENT_ID.toLowerCase());
        result.push({
          id: ev.id,
          subject: ev.subject ?? "",
          start: fromGraphDateTime(ev.start),
          end: fromGraphDateTime(ev.end),
          isAllDay: ev.isAllDay ?? false,
          isCancelled: ev.isCancelled ?? false,
          response: ev.responseStatus?.response ?? "none",
          showAs: ev.showAs ?? "busy",
          isOnlineMeeting: ev.isOnlineMeeting ?? null,
          onlineMeetingProvider: ev.onlineMeetingProvider ?? null,
          joinUrl: ev.onlineMeeting?.joinUrl ?? null,
          location: ev.location?.displayName ?? null,
          blockParentId: parentProp?.value ?? null,
        });
      }
      next = body["@odata.nextLink"];
    }
    return result;
  }

  async createBlock(
    parentId: string,
    parentSubject: string,
    role: TravelRole,
    range: TimeRange,
    kind: BlockKind = "travel",
  ): Promise<string> {
    const payload: GraphEvent = {
      subject: blockSubject(role, parentSubject, kind),
      start: toGraphDateTime(range.start),
      end: toGraphDateTime(range.end),
      showAs: "busy",
      isReminderOn: false,
      sensitivity: "private",
      ...(this.options.categories ? { categories: this.options.categories(kind, role) } : {}),
      body: { contentType: "text", content: "Automatisch angelegt von Travel Time für Outlook." },
      singleValueExtendedProperties: [
        { id: PROP_PARENT_ID, value: parentId },
        { id: PROP_ROLE, value: role },
        { id: PROP_KIND, value: kind },
      ],
    };
    const created = await this.request<GraphEvent>("POST", "/me/events", payload);
    if (!created.id) throw new GraphError("Graph hat keine ID für den neuen Termin geliefert.", 0);
    return created.id;
  }

  async updateBlock(id: string, range: TimeRange, categories?: string[]): Promise<void> {
    await this.request("PATCH", `/me/events/${encodeURIComponent(id)}`, {
      start: toGraphDateTime(range.start),
      end: toGraphDateTime(range.end),
      ...(categories ? { categories } : {}),
    } satisfies GraphEvent);
  }

  /** Kategorienliste des Postfachs. Braucht ein Token mit MailboxSettings.Read(Write). */
  async listMasterCategories(): Promise<MasterCategory[]> {
    const body = await this.request<{ value: { id?: string; displayName?: string; color?: string }[] }>(
      "GET",
      "/me/outlook/masterCategories",
    );
    return body.value
      .filter((c) => c.id && c.displayName)
      .map((c) => ({ id: c.id ?? "", displayName: c.displayName ?? "", color: c.color ?? "none" }));
  }

  async createMasterCategory(displayName: string, color: CategoryColor): Promise<void> {
    await this.request("POST", "/me/outlook/masterCategories", { displayName, color });
  }

  /** Graph erlaubt nur, die Farbe zu ändern, nicht den Namen. */
  async recolorMasterCategory(id: string, color: CategoryColor): Promise<void> {
    await this.request("PATCH", `/me/outlook/masterCategories/${encodeURIComponent(id)}`, { color });
  }

  async deleteBlock(id: string): Promise<void> {
    try {
      await this.request("DELETE", `/me/events/${encodeURIComponent(id)}`);
    } catch (err) {
      // Bereits gelöscht ist für uns kein Fehler.
      if (!(err instanceof GraphError && err.status === 404)) throw err;
    }
  }

  async applyPlan(
    parentId: string,
    parentSubject: string,
    ops: readonly SyncOperation[],
    kind: BlockKind = "travel",
  ): Promise<void> {
    for (const op of ops) {
      switch (op.kind) {
        case "create":
          await this.createBlock(parentId, parentSubject, op.role, op.range, kind);
          break;
        case "update":
          await this.updateBlock(op.id, op.range, this.options.categories?.(kind, op.role));
          break;
        case "delete":
          await this.deleteBlock(op.id);
          break;
      }
    }
  }

  private async request<T = unknown>(method: string, path: string, body?: unknown, attempt = 0): Promise<T> {
    const token = await this.options.getToken();
    const headers: Record<string, string> = {
      Authorization: `Bearer ${token}`,
      Accept: "application/json",
      Prefer: 'outlook.timezone="UTC"',
    };
    const init: RequestInit = { method, headers };
    if (body !== undefined) {
      headers["Content-Type"] = "application/json";
      init.body = JSON.stringify(body);
    }

    // @odata.nextLink liefert absolute URLs; nur Graph-Adressen akzeptieren.
    const url = path.startsWith("https://") ? path : `${this.baseUrl}${path}`;
    if (!url.startsWith(this.baseUrl)) throw new GraphError("Unerwartete Weiterleitungsadresse von Graph.", 0);
    const res = await this.fetchImpl(url, init);

    // Drosselung oder kurzzeitige Störung: einmal nach Retry-After (max. 10 s) wiederholen.
    if ((res.status === 429 || res.status === 503) && attempt < 1) {
      const retryAfter = Number(res.headers.get("Retry-After"));
      await this.sleep(Math.min(Number.isFinite(retryAfter) && retryAfter > 0 ? retryAfter * 1000 : 2000, 10_000));
      return this.request<T>(method, path, body, attempt + 1);
    }

    if (!res.ok) {
      let code: string | undefined;
      let message = `Graph-Anfrage fehlgeschlagen (${res.status}).`;
      try {
        const err = (await res.json()) as { error?: { code?: string; message?: string } };
        code = err.error?.code;
        if (err.error?.message) message = `${message} ${err.error.message}`;
      } catch {
        // Kein JSON im Fehlerfall, Standardmeldung genügt.
      }
      throw new GraphError(message, res.status, code);
    }

    if (res.status === 204) return undefined as T;
    return (await res.json()) as T;
  }
}
