/**
 * Microsoft Graph API — Subscription Management
 *
 * Handles creating, renewing, listing, and deleting Graph webhook
 * subscriptions for meeting transcript and recording change notifications.
 *
 * Uses application-level permissions (client credentials flow).
 *
 * Key resources:
 * - communications/onlineMeetings/getAllTranscripts — fires when any transcript is created
 * - communications/onlineMeetings/getAllRecordings  — fires when any recording is created
 *
 * Docs:
 * - https://learn.microsoft.com/en-us/graph/api/subscription-post-subscriptions
 * - https://learn.microsoft.com/en-us/graph/changenotifications-for-onlinemeeting
 */

import { getAppToken } from './auth';

// ── Types ───────────────────────────────────────────────────────────

export interface GraphSubscription {
  id: string;
  resource: string;
  changeType: string;
  notificationUrl: string;
  expirationDateTime: string;
  clientState?: string;
  creatorId?: string;
  latestSupportedTlsVersion?: string;
}

export interface GraphSubscriptionCreatePayload {
  changeType: string;
  notificationUrl: string;
  resource: string;
  expirationDateTime: string;
  clientState?: string;
  lifecycleNotificationUrl?: string;
}

export interface TranscriptInfo {
  id: string;
  meetingId: string;
  createdDateTime: string;
  contentUrl: string;
}

// ── Subscription Resources ──────────────────────────────────────────

/**
 * Supported subscription resource types for online meeting events.
 */
export const SUBSCRIPTION_RESOURCES = {
  allTranscripts: 'communications/onlineMeetings/getAllTranscripts',
  allRecordings: 'communications/onlineMeetings/getAllRecordings',
} as const;

export type SubscriptionResourceKey = keyof typeof SUBSCRIPTION_RESOURCES;

// ── Graph HTTP Helpers ──────────────────────────────────────────────

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

async function graphRequest(
  method: string,
  path: string,
  body?: unknown
): Promise<Response> {
  const token = await getAppToken();
  const url = `${GRAPH_BASE}${path}`;

  const headers: Record<string, string> = {
    Authorization: `Bearer ${token}`,
    'Content-Type': 'application/json',
  };

  const options: RequestInit = { method, headers };
  if (body) {
    options.body = JSON.stringify(body);
  }

  console.log(`[GRAPH] ${method} ${url}`);
  const res = await fetch(url, options);

  if (!res.ok) {
    const errorBody = await res.text();
    console.error(`[GRAPH] ${res.status} ${res.statusText}: ${errorBody}`);
    throw new Error(`Graph API ${res.status}: ${errorBody}`);
  }

  return res;
}

async function graphGet<T>(path: string): Promise<T> {
  const res = await graphRequest('GET', path);
  return (await res.json()) as T;
}

async function graphPost<T>(path: string, body: unknown): Promise<T> {
  const res = await graphRequest('POST', path, body);
  return (await res.json()) as T;
}

async function graphPatch<T>(path: string, body: unknown): Promise<T> {
  const res = await graphRequest('PATCH', path, body);
  return (await res.json()) as T;
}

async function graphDelete(path: string): Promise<void> {
  await graphRequest('DELETE', path);
}

// ── Subscription Management ─────────────────────────────────────────

/**
 * Calculate expiration datetime for a subscription.
 * Online meeting resources support max ~4230 minutes (~70.5 hours).
 * We default to 4200 minutes (~70 hours) to leave a buffer.
 */
export function calculateExpiry(minutes: number = 4200): string {
  const expiry = new Date(Date.now() + minutes * 60 * 1000);
  return expiry.toISOString();
}

/**
 * Create a new Graph webhook subscription.
 */
export async function createSubscription(
  resource: string,
  notificationUrl: string,
  clientState?: string,
  expirationMinutes: number = 4200
): Promise<GraphSubscription> {
  const payload: GraphSubscriptionCreatePayload = {
    changeType: 'created',
    notificationUrl,
    resource,
    expirationDateTime: calculateExpiry(expirationMinutes),
    lifecycleNotificationUrl: notificationUrl,
  };

  if (clientState) {
    payload.clientState = clientState;
  }

  console.log(`[GRAPH] Creating subscription for resource: ${resource}`);
  console.log(`[GRAPH] Notification URL: ${notificationUrl}`);
  console.log(`[GRAPH] Expiry: ${payload.expirationDateTime}`);

  return graphPost<GraphSubscription>('/subscriptions', payload);
}

/**
 * Renew an existing subscription by extending its expiration.
 */
export async function renewSubscription(
  subscriptionId: string,
  expirationMinutes: number = 4200
): Promise<GraphSubscription> {
  const payload = {
    expirationDateTime: calculateExpiry(expirationMinutes),
  };

  console.log(`[GRAPH] Renewing subscription ${subscriptionId}`);
  return graphPatch<GraphSubscription>(`/subscriptions/${subscriptionId}`, payload);
}

/**
 * Delete a subscription.
 */
export async function deleteSubscription(subscriptionId: string): Promise<void> {
  console.log(`[GRAPH] Deleting subscription ${subscriptionId}`);
  await graphDelete(`/subscriptions/${subscriptionId}`);
}

/**
 * List all active subscriptions for this application.
 */
export async function listGraphSubscriptions(): Promise<GraphSubscription[]> {
  const data = await graphGet<{ value: GraphSubscription[] }>('/subscriptions');
  return data.value || [];
}

/**
 * Get a specific subscription by ID.
 */
export async function getGraphSubscription(subscriptionId: string): Promise<GraphSubscription> {
  return graphGet<GraphSubscription>(`/subscriptions/${subscriptionId}`);
}

// ── Transcript/Recording Retrieval ──────────────────────────────────

/**
 * Get transcript content for a specific user's meeting transcript.
 * Used when processing a notification to fetch the actual transcript text.
 *
 * @param userId - The user's ID (from the notification resource path)
 * @param meetingId - The online meeting ID
 * @param transcriptId - The transcript ID
 * @returns The transcript content as plain text
 */
export async function getTranscriptContent(
  userId: string,
  meetingId: string,
  transcriptId: string
): Promise<string> {
  const token = await getAppToken();
  const url = `${GRAPH_BASE}/users/${userId}/onlineMeetings/${meetingId}/transcripts/${transcriptId}/content`;

  const res = await fetch(url, {
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: 'text/vtt',
    },
  });

  if (!res.ok) {
    const errorBody = await res.text();
    throw new Error(`Graph API ${res.status}: ${errorBody}`);
  }

  return res.text();
}

/**
 * Get recording content URL for a specific user's meeting recording.
 *
 * @param userId - The user's ID
 * @param meetingId - The online meeting ID
 * @param recordingId - The recording ID
 * @returns The recording content download URL
 */
export async function getRecordingContentUrl(
  userId: string,
  meetingId: string,
  recordingId: string
): Promise<string> {
  const token = await getAppToken();
  const url = `${GRAPH_BASE}/users/${userId}/onlineMeetings/${meetingId}/recordings/${recordingId}/content`;

  // Recording content returns a redirect to the download URL
  const res = await fetch(url, {
    headers: {
      Authorization: `Bearer ${token}`,
    },
    redirect: 'manual',
  });

  if (res.status === 302 || res.status === 301) {
    return res.headers.get('Location') || url;
  }

  // If no redirect, return the original URL
  return url;
}

/**
 * Get meeting details by user ID and meeting ID.
 */
export async function getMeetingDetails(
  userId: string,
  meetingId: string
): Promise<{ subject: string; startDateTime: string; endDateTime: string }> {
  const data = await graphGet<{
    subject: string;
    startDateTime: string;
    endDateTime: string;
  }>(`/users/${userId}/onlineMeetings/${meetingId}`);

  return {
    subject: data.subject || 'Unknown Meeting',
    startDateTime: data.startDateTime,
    endDateTime: data.endDateTime,
  };
}
