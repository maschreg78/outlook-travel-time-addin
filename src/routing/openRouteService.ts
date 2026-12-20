/**
 * openrouteservice (HeiGIT, Heidelberg, OSM-Daten). Kostenloser Standard-Plan nach Registrierung:
 * https://openrouteservice.org/dev/#/signup
 *
 * Der Schlüssel wird im Authorization-Header gesendet, nicht in der URL, damit er nicht in
 * Browser-Verläufen oder Proxy-Logs landet.
 */
import type { RouteEstimate, RoutingProvider } from "../core/routing";
import type { FetchLike } from "../graph/calendarClient";

const BASE_URL = "https://api.openrouteservice.org";
const ATTRIBUTION = "© openrouteservice.org | © OpenStreetMap-Mitwirkende";

type LonLat = [number, number];

export class RoutingError extends Error {
  constructor(
    message: string,
    readonly status = 0,
  ) {
    super(message);
    this.name = "RoutingError";
  }
}

export class OpenRouteServiceProvider implements RoutingProvider {
  readonly id = "openrouteservice" as const;
  private readonly fetchImpl: FetchLike;
  /** Zwischenspeicher für Geocoding, um das Gratis-Kontingent zu schonen. */
  private readonly geocodeCache = new Map<string, LonLat>();

  constructor(
    private readonly apiKey: string,
    fetchImpl?: FetchLike,
  ) {
    if (!apiKey.trim()) throw new RoutingError("Kein openrouteservice-Schlüssel hinterlegt.");
    this.fetchImpl = fetchImpl ?? ((input, init) => fetch(input, init));
  }

  async estimate(from: string, to: string): Promise<RouteEstimate> {
    const [start, end] = await Promise.all([this.geocode(from), this.geocode(to)]);
    const body = await this.request<{ routes?: { summary?: { distance?: number; duration?: number } }[] }>(
      "/v2/directions/driving-car",
      { method: "POST", body: JSON.stringify({ coordinates: [start, end] }) },
    );
    const summary = body.routes?.[0]?.summary;
    if (summary?.duration == null || summary.distance == null) {
      throw new RoutingError("Keine Route gefunden.");
    }
    return {
      durationMinutes: summary.duration / 60,
      distanceKm: Math.round(summary.distance / 100) / 10,
      attribution: ATTRIBUTION,
    };
  }

  private async geocode(address: string): Promise<LonLat> {
    const key = address.trim().toLowerCase();
    if (!key) throw new RoutingError("Start- oder Zieladresse fehlt.");
    const cached = this.geocodeCache.get(key);
    if (cached) return cached;

    const query = new URLSearchParams({ text: address.trim(), size: "1" });
    const body = await this.request<{ features?: { geometry?: { coordinates?: number[] } }[] }>(
      `/geocode/search?${query.toString()}`,
      { method: "GET" },
    );
    const coords = body.features?.[0]?.geometry?.coordinates;
    if (coords?.length !== 2 || typeof coords[0] !== "number" || typeof coords[1] !== "number") {
      throw new RoutingError(`Adresse nicht gefunden: ${address.trim()}`);
    }
    const lonLat: LonLat = [coords[0], coords[1]];
    this.geocodeCache.set(key, lonLat);
    return lonLat;
  }

  private async request<T>(path: string, init: { method: string; body?: string }): Promise<T> {
    const headers: Record<string, string> = { Authorization: this.apiKey, Accept: "application/json, application/geo+json" };
    if (init.body !== undefined) headers["Content-Type"] = "application/json";
    const res = await this.fetchImpl(`${BASE_URL}${path}`, { ...init, headers });
    if (res.status === 401 || res.status === 403) throw new RoutingError("openrouteservice-Schlüssel ungültig.", res.status);
    if (res.status === 429) throw new RoutingError("Tageskontingent von openrouteservice erreicht.", res.status);
    if (!res.ok) throw new RoutingError(`openrouteservice-Fehler (${res.status}).`, res.status);
    return (await res.json()) as T;
  }
}
