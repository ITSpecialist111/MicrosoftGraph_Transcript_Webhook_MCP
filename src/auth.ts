/**
 * MSAL Authentication Module — Client Credentials Flow
 *
 * Acquires a Microsoft Graph access token using the OAuth 2.0 client
 * credentials flow (application-level). Unlike the delegated OBO flow
 * in the companion Transcripts MCP Server, this grants the application
 * access to ALL users' data — scoped by the application permissions
 * configured in Azure AD.
 *
 * Security note: Application permissions are powerful. This server should
 * be deployed with appropriate network isolation and monitoring.
 */

import {
  ConfidentialClientApplication,
  Configuration,
  ClientCredentialRequest,
} from '@azure/msal-node';

// ── Configuration ───────────────────────────────────────────────────
const AZURE_CLIENT_ID = process.env.AZURE_CLIENT_ID || '';
const AZURE_CLIENT_SECRET = process.env.AZURE_CLIENT_SECRET || '';
const AZURE_TENANT_ID = process.env.AZURE_TENANT_ID || '';

if (!AZURE_CLIENT_ID || !AZURE_CLIENT_SECRET || !AZURE_TENANT_ID) {
  console.warn(
    '[AUTH] Missing one or more required env vars: AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, AZURE_TENANT_ID'
  );
}

const msalConfig: Configuration = {
  auth: {
    clientId: AZURE_CLIENT_ID,
    authority: `https://login.microsoftonline.com/${AZURE_TENANT_ID}`,
    clientSecret: AZURE_CLIENT_SECRET,
  },
};

const cca = new ConfidentialClientApplication(msalConfig);

// Client credentials flow uses .default scope
const GRAPH_SCOPE = 'https://graph.microsoft.com/.default';

// ── Public API ──────────────────────────────────────────────────────

/**
 * Acquire a Graph access token using the client credentials flow.
 * This token has application-level permissions — no user context.
 *
 * @returns A valid Microsoft Graph access token
 */
export async function getAppToken(): Promise<string> {
  const request: ClientCredentialRequest = {
    scopes: [GRAPH_SCOPE],
  };

  const result = await cca.acquireTokenByClientCredential(request);

  if (!result || !result.accessToken) {
    throw new Error('Client credentials token acquisition failed — no access token returned');
  }

  return result.accessToken;
}

/**
 * Returns the configured tenant ID (used for subscription resource paths).
 */
export function getTenantId(): string {
  return AZURE_TENANT_ID;
}

/**
 * Returns the configured client ID.
 */
export function getClientId(): string {
  return AZURE_CLIENT_ID;
}
