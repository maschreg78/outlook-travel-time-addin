/**
 * Anmeldung per Nested App Authentication (NAA): Outlook vermittelt das Token,
 * der Nutzer muss sich in der Regel nicht erneut anmelden.
 * https://learn.microsoft.com/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in
 */
import {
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

export async function getGraphToken({ interactive }: TokenOptions): Promise<string> {
  const pca = await getPca();
  const request = { scopes: [...GRAPH_SCOPES] };
  try {
    const result = await pca.acquireTokenSilent(request);
    return result.accessToken;
  } catch (err) {
    if (!interactive || !(err instanceof InteractionRequiredAuthError)) throw err;
    const result = await pca.acquireTokenPopup(request);
    return result.accessToken;
  }
}
