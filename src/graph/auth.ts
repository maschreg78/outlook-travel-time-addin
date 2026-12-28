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

function getPca(): Promise<IPublicClientApplication> {
  if (!isAuthConfigured()) {
    return Promise.reject(new Error("Keine Entra-Client-ID konfiguriert (src/config.ts). Siehe README."));
  }
  pcaPromise ??= createNestablePublicClientApplication({
    auth: { clientId: ENTRA_CLIENT_ID, authority: ENTRA_AUTHORITY },
    // Die JavaScript-only-Runtime im klassischen Outlook kennt kein localStorage.
    cache: { cacheLocation: "memoryStorage" },
  });
  return pcaPromise;
}

export interface TokenOptions {
  /** Darf ein Anmeldefenster geöffnet werden? In Event-Handlern nicht erlaubt. */
  interactive: boolean;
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

export async function getGraphToken({ interactive }: TokenOptions): Promise<string> {
  if (!isNaaSupported()) {
    throw new Error("Diese Outlook-Version unterstützt die Anmeldung per NAA nicht. Bitte Outlook aktualisieren.");
  }
  const pca = await getPca();
  const request = { scopes: [...GRAPH_SCOPES] };
  try {
    const result = await pca.acquireTokenSilent(request);
    return result.accessToken;
  } catch (err) {
    console.warn("Travel Time: stille Anmeldung fehlgeschlagen.", err);
    if (!(err instanceof InteractionRequiredAuthError)) throw err;
    if (!interactive) throw new SignInRequiredError();
    try {
      const result = await pca.acquireTokenPopup(request);
      return result.accessToken;
    } catch (popupErr) {
      console.error("Travel Time: interaktive Anmeldung fehlgeschlagen.", popupErr);
      throw popupErr;
    }
  }
}
