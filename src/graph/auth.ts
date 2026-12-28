/**
 * Anmeldung per Nested App Authentication (NAA): Outlook vermittelt das Token,
 * der Nutzer muss sich in der Regel nicht erneut anmelden.
 * https://learn.microsoft.com/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in
 */
import {
  AuthError,
  createNestablePublicClientApplication,
  InteractionRequiredAuthError,
  type IPublicClientApplication,
} from "@azure/msal-browser";
import { ENTRA_AUTHORITY, ENTRA_CLIENT_ID, GRAPH_SCOPES, isAuthConfigured } from "../config";

let pcaPromise: Promise<IPublicClientApplication> | undefined;
/** Laufende Token-Anfrage: parallele Aufrufer teilen sie, damit nie zwei Anmeldefenster gleichzeitig starten. */
const inFlight = new Map<string, Promise<string>>();

/**
 * Leere Seite, auf die das Anmelde-Popup zurückleitet, falls Outlook kein NAA anbietet und MSAL
 * auf die normale Browser-Anmeldung ausweicht. Muss in Entra als SPA-Umleitungs-URI eingetragen sein.
 */
function withRedirect(): { redirectUri?: string } {
  const uri = redirectUri();
  return uri ? { redirectUri: uri } : {};
}

function redirectUri(): string | undefined {
  // In der JavaScript-only-Runtime des klassischen Outlook gibt es keine Seitenadresse.
  const href = typeof window !== "undefined" ? (window.location as Location | undefined)?.href : undefined;
  return href ? new URL("redirect.html", href).href : undefined;
}

function getPca(): Promise<IPublicClientApplication> {
  if (!isAuthConfigured()) {
    return Promise.reject(new Error("Keine Entra-Client-ID konfiguriert (src/config.ts). Siehe README."));
  }
  pcaPromise ??= createNestablePublicClientApplication({
    auth: { clientId: ENTRA_CLIENT_ID, authority: ENTRA_AUTHORITY, ...withRedirect() },
    // Die JavaScript-only-Runtime im klassischen Outlook kennt kein localStorage.
    cache: { cacheLocation: "memoryStorage" },
  });
  return pcaPromise;
}

export interface TokenOptions {
  /** Darf ein Anmeldefenster geöffnet werden? In Event-Handlern nicht erlaubt. */
  interactive: boolean;
  /** Abweichende Berechtigungen, z. B. für die Kategorienliste. Standard: Kalender. */
  scopes?: readonly string[];
}

/** Wird geworfen, wenn eine Anmeldung nötig ist, aber kein Fenster geöffnet werden darf. */
export class SignInRequiredError extends Error {
  constructor() {
    super("Anmeldung erforderlich.");
    this.name = "SignInRequiredError";
  }
}

/** NAA wird erst ab bestimmten Outlook-Versionen unterstützt. */
export function isNaaSupported(): boolean {
  return Office.context.requirements.isSetSupported("NestedAppAuth", "1.1");
}

/**
 * Macht Anmeldefehler diagnostizierbar: MSAL-Fehlercode, Unter-Code und Korrelations-ID,
 * damit sich die Ursache in den Entra-Anmeldeprotokollen oder per Support nachvollziehen lässt.
 */
export function describeAuthError(err: unknown): string {
  if (err instanceof AuthError) {
    const parts = [`Anmeldung fehlgeschlagen (${err.errorCode || "unbekannt"}${err.subError ? `/${err.subError}` : ""}).`];
    if (err.errorMessage) parts.push(err.errorMessage);
    if (err.correlationId) parts.push(`Korrelations-ID: ${err.correlationId}`);
    return parts.join(" ");
  }
  return err instanceof Error ? err.message : String(err);
}

export async function getGraphToken(options: TokenOptions): Promise<string> {
  const scopes = [...(options.scopes ?? GRAPH_SCOPES)];
  const key = scopes.join(" ");
  const running = inFlight.get(key);
  if (running) {
    try {
      return await running;
    } catch (err) {
      // Eine stille Anfrage, die Anmeldung braucht, darf eine interaktive nicht blockieren.
      if (!(options.interactive && err instanceof SignInRequiredError)) throw err;
    }
  }
  let next = inFlight.get(key);
  if (!next) {
    next = acquireGraphToken(options.interactive, scopes).finally(() => inFlight.delete(key));
    inFlight.set(key, next);
  }
  return next;
}

async function acquireGraphToken(interactive: boolean, scopes: string[]): Promise<string> {
  if (!isNaaSupported()) {
    throw new Error("Diese Outlook-Version unterstützt die Anmeldung per NAA nicht. Bitte Outlook aktualisieren.");
  }
  const pca = await getPca();
  const request = { scopes };
  try {
    const result = await pca.acquireTokenSilent(request);
    return result.accessToken;
  } catch (err) {
    console.warn("Travel Time: stille Anmeldung fehlgeschlagen.", err);
    if (!(err instanceof InteractionRequiredAuthError)) throw err;
    if (!interactive) throw new SignInRequiredError();
    try {
      // Ein abgebrochenes früheres Popup hinterlässt sonst den Zustand "interaction_in_progress".
      const result = await pca.acquireTokenPopup({ ...request, overrideInteractionInProgress: true });
      return result.accessToken;
    } catch (popupErr) {
      console.error("Travel Time: interaktive Anmeldung fehlgeschlagen.", popupErr);
      throw popupErr;
    }
  }
}
