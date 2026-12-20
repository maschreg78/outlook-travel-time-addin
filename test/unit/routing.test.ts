import { describe, expect, it, vi } from "vitest";
import { mapsRouteUrl, roundUpMinutes } from "../../src/core/routing";
import type { FetchLike } from "../../src/graph/calendarClient";
import { OpenRouteServiceProvider, RoutingError } from "../../src/routing/openRouteService";

const json = (status: number, body: unknown) =>
  new Response(JSON.stringify(body), { status, headers: { "Content-Type": "application/json" } });

const feature = (lon: number, lat: number) => ({ features: [{ geometry: { coordinates: [lon, lat] } }] });

describe("roundUpMinutes", () => {
  it.each([
    [0, 0],
    [1, 5],
    [5, 5],
    [22.4, 25],
    [-3, 0],
  ])("%d -> %d", (input, expected) => {
    expect(roundUpMinutes(input)).toBe(expected);
  });
});

describe("mapsRouteUrl", () => {
  it("kodiert Start und Ziel sicher", () => {
    expect(mapsRouteUrl("Marienplatz 1, München", "A&B~C")).toBe(
      "https://www.bing.com/maps?rtp=adr.Marienplatz%201%2C%20M%C3%BCnchen~adr.A%26B%20C",
    );
  });
});

describe("OpenRouteServiceProvider", () => {
  it("geocodiert, berechnet die Route und sendet den Schlüssel nur im Header", async () => {
    const fetch = vi.fn<FetchLike>(async (url) => {
      if (url.includes("/geocode/search")) {
        return json(200, url.includes("Start") ? feature(11.57, 48.13) : feature(11.6, 48.15));
      }
      return json(200, { routes: [{ summary: { distance: 12345, duration: 1290 } }] });
    });
    const provider = new OpenRouteServiceProvider("geheim", fetch);

    const route = await provider.estimate("Start", "Ziel");
    expect(route.distanceKm).toBe(12.3);
    expect(route.durationMinutes).toBeCloseTo(21.5);
    expect(route.attribution).toContain("OpenStreetMap");

    for (const [url, init] of fetch.mock.calls) {
      expect(url).not.toContain("geheim");
      expect((init?.headers as Record<string, string>).Authorization).toBe("geheim");
    }
    const directions = fetch.mock.calls.find(([url]) => url.includes("/v2/directions/"));
    expect(JSON.parse(directions![1]!.body as string)).toEqual({ coordinates: [[11.57, 48.13], [11.6, 48.15]] });
  });

  it("speichert Geocoding-Ergebnisse zwischen", async () => {
    const fetch = vi.fn<FetchLike>(async (url) =>
      url.includes("/geocode/") ? json(200, feature(1, 2)) : json(200, { routes: [{ summary: { distance: 1, duration: 60 } }] }),
    );
    const provider = new OpenRouteServiceProvider("k", fetch);
    await provider.estimate("A", "B");
    await provider.estimate("a ", "B");
    expect(fetch.mock.calls.filter(([url]) => url.includes("/geocode/"))).toHaveLength(2);
  });

  it("meldet ungültige Schlüssel und erschöpftes Kontingent verständlich", async () => {
    await expect(new OpenRouteServiceProvider("k", async () => json(403, {})).estimate("A", "B")).rejects.toThrow("ungültig");
    await expect(new OpenRouteServiceProvider("k", async () => json(429, {})).estimate("A", "B")).rejects.toThrow(/kontingent/i);
  });

  it("verlangt einen Schlüssel", () => {
    expect(() => new OpenRouteServiceProvider("  ")).toThrow(RoutingError);
  });

  it("meldet unbekannte Adressen", async () => {
    const provider = new OpenRouteServiceProvider("k", async () => json(200, { features: [] }));
    await expect(provider.estimate("Nirgendwo", "B")).rejects.toThrow("Adresse nicht gefunden");
  });
});
