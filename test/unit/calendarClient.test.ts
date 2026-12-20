import { describe, expect, it, vi } from "vitest";
import { CalendarClient, GraphError, odataString, PROP_KIND, PROP_PARENT_ID, PROP_ROLE, type FetchLike } from "../../src/graph/calendarClient";

function jsonResponse(status: number, body?: unknown, headers: Record<string, string> = {}): Response {
  return new Response(body === undefined ? null : JSON.stringify(body), {
    status,
    headers: { "Content-Type": "application/json", ...headers },
  });
}

function makeClient(responses: Response[]) {
  const fetch = vi.fn<FetchLike>(async () => {
    const next = responses.shift();
    if (!next) throw new Error("Unerwarteter Aufruf");
    return next;
  });
  const client = new CalendarClient({
    getToken: async () => "test-token",
    fetch,
    baseUrl: "https://graph.test/v1.0",
    sleep: async () => undefined,
  });
  return { client, fetch };
}

describe("odataString", () => {
  it("verdoppelt einfache Anführungszeichen", () => {
    expect(odataString("O'Brien")).toBe("'O''Brien'");
  });
});

describe("CalendarClient", () => {
  it("listet Blöcke mit Filter auf die Termin-ID und liest die Rolle", async () => {
    const { client, fetch } = makeClient([
      jsonResponse(200, {
        value: [
          {
            id: "blk1",
            start: { dateTime: "2026-12-21T09:30:00.0000000", timeZone: "UTC" },
            end: { dateTime: "2026-12-21T10:00:00.0000000", timeZone: "UTC" },
            singleValueExtendedProperties: [{ id: PROP_ROLE, value: "before" }],
          },
          { id: "fremd", start: { dateTime: "2026-12-21T09:00:00" }, end: { dateTime: "2026-12-21T09:10:00" } },
        ],
      }),
    ]);

    const blocks = await client.listBlocks("AAMk'x");
    expect(blocks).toEqual([
      { id: "blk1", role: "before", start: new Date("2026-12-21T09:30:00Z"), end: new Date("2026-12-21T10:00:00Z") },
    ]);

    const [url, init] = fetch.mock.calls[0]!;
    const params = new URL(url).searchParams;
    expect(params.get("$filter")).toContain(`ep/id eq '${PROP_PARENT_ID}'`);
    expect(params.get("$filter")).toContain("ep/value eq 'AAMk''x'");
    expect((init?.headers as Record<string, string>).Authorization).toBe("Bearer test-token");
    expect((init?.headers as Record<string, string>).Prefer).toBe('outlook.timezone="UTC"');
  });

  it("legt Blöcke als privat, beschäftigt und ohne Erinnerung an", async () => {
    const { client, fetch } = makeClient([jsonResponse(201, { id: "neu" })]);
    const id = await client.createBlock("parent", "Kunde", "after", {
      start: new Date("2026-12-21T11:00:00Z"),
      end: new Date("2026-12-21T11:30:00Z"),
    });
    expect(id).toBe("neu");
    const body = JSON.parse(fetch.mock.calls[0]![1]!.body as string) as unknown;
    expect(body).toMatchObject({
      subject: "Rückreise: Kunde",
      showAs: "busy",
      isReminderOn: false,
      sensitivity: "private",
      start: { dateTime: "2026-12-21T11:00:00.000", timeZone: "UTC" },
      singleValueExtendedProperties: [
        { id: PROP_PARENT_ID, value: "parent" },
        { id: PROP_ROLE, value: "after" },
        { id: PROP_KIND, value: "travel" },
      ],
    });
  });

  it("wiederholt nach Drosselung (429) genau einmal", async () => {
    const { client, fetch } = makeClient([jsonResponse(429, {}, { "Retry-After": "1" }), jsonResponse(204)]);
    await client.updateBlock("x", { start: new Date(), end: new Date() });
    expect(fetch).toHaveBeenCalledTimes(2);
  });

  it("wirft GraphError mit Status und Code", async () => {
    const { client } = makeClient([jsonResponse(403, { error: { code: "ErrorAccessDenied", message: "Nope" } })]);
    await expect(client.listBlocks("p")).rejects.toMatchObject({ name: "GraphError", status: 403, code: "ErrorAccessDenied" });
  });

  it("ignoriert 404 beim Löschen", async () => {
    const { client } = makeClient([jsonResponse(404, { error: { code: "ErrorItemNotFound" } })]);
    await expect(client.deleteBlock("weg")).resolves.toBeUndefined();
  });

  it("gibt andere Fehler beim Löschen weiter", async () => {
    const { client } = makeClient([jsonResponse(500, {})]);
    await expect(client.deleteBlock("x")).rejects.toBeInstanceOf(GraphError);
  });

  it("liest die Kalenderansicht seitenweise und erkennt eigene Blöcke", async () => {
    const ev = (id: string, extra: object = {}) => ({
      id,
      subject: id,
      start: { dateTime: "2026-12-21T10:00:00.0000000" },
      end: { dateTime: "2026-12-21T10:30:00.0000000" },
      ...extra,
    });
    const { client, fetch } = makeClient([
      jsonResponse(200, {
        value: [ev("m1", { isOnlineMeeting: true, onlineMeetingProvider: "teamsForBusiness", responseStatus: { response: "accepted" } })],
        "@odata.nextLink": "https://graph.test/v1.0/me/calendarView?$skiptoken=abc",
      }),
      jsonResponse(200, { value: [ev("b1", { singleValueExtendedProperties: [{ id: PROP_PARENT_ID, value: "m1" }] })] }),
    ]);
    const events = await client.listCalendarView({ start: new Date("2026-12-21T00:00:00Z"), end: new Date("2026-12-22T00:00:00Z") });
    expect(events.map((e) => [e.id, e.blockParentId, e.onlineMeetingProvider])).toEqual([
      ["m1", null, "teamsForBusiness"],
      ["b1", "m1", null],
    ]);
    expect(fetch.mock.calls[1]![0]).toBe("https://graph.test/v1.0/me/calendarView?$skiptoken=abc");
  });

  it("folgt keinen Weiterleitungen auf fremde Hosts", async () => {
    const { client } = makeClient([
      jsonResponse(200, { value: [], "@odata.nextLink": "https://evil.example/steal" }),
    ]);
    await expect(client.listCalendarView({ start: new Date(), end: new Date() })).rejects.toThrow("Weiterleitungsadresse");
  });
});
