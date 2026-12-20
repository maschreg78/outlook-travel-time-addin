/**
 * Optionale automatische Fahrzeit ("Bring your own key").
 *
 * Der Herausgeber betreibt keinen Server und keinen gemeinsamen Schlüssel. Jeder Nutzer trägt
 * seinen eigenen, kostenlosen Schlüssel eines Kartendienstes ein. Ohne Schlüssel bleibt das
 * Add-in voll nutzbar, nur die automatische Berechnung entfällt.
 */
export interface RouteEstimate {
  durationMinutes: number;
  distanceKm: number;
  /** Quellenhinweis, den der Anbieter verlangt (z. B. OpenStreetMap). */
  attribution: string;
}

export interface RoutingProvider {
  readonly id: "openrouteservice" | "azuremaps";
  estimate(from: string, to: string): Promise<RouteEstimate>;
}

/** Rundet auf volle 5 Minuten auf, damit Reiseblöcke nicht minutengenau "zu knapp" sind. */
export function roundUpMinutes(minutes: number, step = 5): number {
  if (!Number.isFinite(minutes) || minutes <= 0) return 0;
  return Math.ceil(minutes / step) * step;
}

/**
 * Deep Link "Route in Karten öffnen". Keine eingebettete Karte und kein Schlüssel nötig.
 * Bing Maps verarbeitet Adressen per `rtp=adr.<Start>~adr.<Ziel>`.
 */
export function mapsRouteUrl(from: string, to: string): string {
  const enc = (s: string) => encodeURIComponent(s.trim().replace(/~/g, " "));
  return `https://www.bing.com/maps?rtp=adr.${enc(from)}~adr.${enc(to)}`;
}
