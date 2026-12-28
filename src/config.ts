/**
 * Zentrale Konfiguration.
 *
 * Die Client-ID ist kein Geheimnis (öffentlicher SPA-Client), muss aber zu Ihrer eigenen
 * App-Registrierung in Microsoft Entra ID passen. Siehe README, Abschnitt "App-Registrierung".
 */
export const ENTRA_CLIENT_ID: string = "789974e1-db0b-4dbc-8795-9dfad5a988c1";

/** "common" erlaubt private Microsoft-Konten (outlook.com/hotmail) und Geschäftskonten. */
export const ENTRA_AUTHORITY = "https://login.microsoftonline.com/common";

/** Minimal nötige Graph-Berechtigung (delegiert). */
export const GRAPH_SCOPES = ["Calendars.ReadWrite"] as const;
/**
 * Nur für „Farben in Outlook anlegen“: Kategorienliste des Postfachs bearbeiten.
 * Wird erst beim Klick angefragt, nicht bei der normalen Anmeldung.
 */
export const CATEGORY_SCOPES = ["MailboxSettings.ReadWrite"] as const;

export const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";

/**
 * Eigener Namensraum für die erweiterten MAPI-Eigenschaften, mit denen Reiseblöcke
 * ihrem Termin zugeordnet werden. Niemals ändern, sonst findet das Add-in bestehende Blöcke nicht mehr.
 */
export const EXTENDED_PROPERTY_NAMESPACE = "{11065c95-2900-40b8-9d5a-8f51ea9a4ef2}";

export function isAuthConfigured(): boolean {
  return ENTRA_CLIENT_ID !== "00000000-0000-0000-0000-000000000000";
}
