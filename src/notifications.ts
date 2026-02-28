/**
 * Webhook Notification Handler
 *
 * Processes incoming Graph change notifications for meeting transcripts
 * and recordings. Handles the validation handshake and dispatches
 * notification processing.
 *
 * Graph webhook flow:
 * 1. We POST /subscriptions to Graph → Graph POSTs to our notificationUrl
 *    with a validationToken query param → we echo it back (plain text 200)
 * 2. When a resource changes, Graph POSTs a notification payload to our
 *    notificationUrl → we process it and respond 202 Accepted
 *
 * Docs:
 * - https://learn.microsoft.com/en-us/graph/api/resources/webhooks
 * - https://learn.microsoft.com/en-us/graph/changenotifications-for-onlinemeeting
 */

import { Request, Response } from 'express';
import {
  logNotification,
  getSubscription,
  NotificationRecord,
} from './store';
import {
  getTranscriptContent,
  getRecordingContentUrl,
  getMeetingDetails,
} from './graph';

// ── Types ───────────────────────────────────────────────────────────

interface ChangeNotification {
  subscriptionId: string;
  changeType: string;
  resource: string;
  resourceData?: {
    id?: string;
    '@odata.type'?: string;
    '@odata.id'?: string;
    [key: string]: unknown;
  };
  clientState?: string;
  tenantId: string;
  subscriptionExpirationDateTime?: string;
  lifecycleEvent?: string;
}

interface NotificationPayload {
  value: ChangeNotification[];
}

// ── Notification Handler ────────────────────────────────────────────

/**
 * Express handler for the webhook notification endpoint.
 *
 * Handles two scenarios:
 * 1. Validation: Graph sends ?validationToken=xxx → respond with token as plain text
 * 2. Notification: Graph POSTs notification payload → process and respond 202
 */
export function handleNotification(req: Request, res: Response): void {
  // ── Validation Handshake ──────────────────────────────────────
  const validationToken = req.query.validationToken;
  if (validationToken) {
    console.log('[WEBHOOK] Validation handshake received');
    res.set('Content-Type', 'text/plain');
    res.status(200).send(validationToken as string);
    return;
  }

  // ── Lifecycle Events ──────────────────────────────────────────
  const payload = req.body as NotificationPayload;

  if (!payload?.value || !Array.isArray(payload.value)) {
    console.warn('[WEBHOOK] Invalid notification payload — missing value array');
    res.status(400).json({ error: 'Invalid notification payload' });
    return;
  }

  // Respond 202 immediately — Graph requires response within 3 seconds
  res.status(202).send();

  // Process notifications asynchronously
  for (const notification of payload.value) {
    processNotification(notification).catch((err) => {
      console.error(`[WEBHOOK] Error processing notification: ${err}`);
    });
  }
}

// ── Notification Processing ─────────────────────────────────────────

async function processNotification(notification: ChangeNotification): Promise<void> {
  const {
    subscriptionId,
    changeType,
    resource,
    tenantId,
    resourceData,
    lifecycleEvent,
  } = notification;

  console.log(`[WEBHOOK] Notification received:`);
  console.log(`  Subscription: ${subscriptionId}`);
  console.log(`  Change type: ${changeType}`);
  console.log(`  Resource: ${resource}`);
  console.log(`  Tenant: ${tenantId}`);

  // Handle lifecycle events (subscription about to expire, etc.)
  if (lifecycleEvent) {
    console.log(`[WEBHOOK] Lifecycle event: ${lifecycleEvent}`);
    await handleLifecycleEvent(notification);
    return;
  }

  // Check if we know about this subscription
  const sub = getSubscription(subscriptionId);
  if (!sub) {
    console.warn(`[WEBHOOK] Unknown subscription ID: ${subscriptionId}`);
  }

  // Parse the resource path to extract IDs
  const parsed = parseResourcePath(resource);

  // Build the notification record
  const record: NotificationRecord = {
    receivedAt: new Date().toISOString(),
    subscriptionId,
    resource,
    changeType,
    tenantId,
    resourceData: resourceData as Record<string, unknown>,
    processed: false,
    result: parsed
      ? `Detected ${parsed.type} for user ${parsed.userId}, meeting ${parsed.meetingId}`
      : `Resource path: ${resource}`,
    parsedIds: parsed || undefined,
  };

  // Auto-fetch content if we have parsed IDs
  if (parsed) {
    console.log(`[WEBHOOK] Auto-fetching content for ${parsed.type}...`);

    // Fetch meeting details
    try {
      const meeting = await getMeetingDetails(parsed.userId, parsed.meetingId);
      record.meetingSubject = meeting.subject;
      console.log(`[WEBHOOK] Meeting subject: ${meeting.subject}`);
    } catch (err) {
      console.warn(`[WEBHOOK] Could not fetch meeting details: ${err instanceof Error ? err.message : err}`);
    }

    // Fetch transcript content or recording URL
    try {
      if (parsed.type === 'transcript') {
        const content = await getTranscriptContent(parsed.userId, parsed.meetingId, parsed.resourceId);
        record.transcriptContent = content;
        record.result = `Transcript fetched (${content.length} chars) for meeting "${record.meetingSubject || 'Unknown'}"`;
        console.log(`[WEBHOOK] Transcript fetched: ${content.length} characters`);
      } else if (parsed.type === 'recording') {
        const url = await getRecordingContentUrl(parsed.userId, parsed.meetingId, parsed.resourceId);
        record.recordingUrl = url;
        record.result = `Recording URL obtained for meeting "${record.meetingSubject || 'Unknown'}"`;
        console.log(`[WEBHOOK] Recording URL: ${url}`);
      }
      record.processed = true;
    } catch (err) {
      const errMsg = err instanceof Error ? err.message : String(err);
      record.result = `${parsed.type} detected but content fetch failed: ${errMsg}`;
      record.processed = false;
      console.error(`[WEBHOOK] Content fetch failed: ${errMsg}`);
    }
  }

  logNotification(record);

  console.log(`[WEBHOOK] Notification processed successfully`);
  if (parsed) {
    console.log(`  Type: ${parsed.type}`);
    console.log(`  User ID: ${parsed.userId}`);
    console.log(`  Meeting ID: ${parsed.meetingId}`);
    console.log(`  Resource ID: ${parsed.resourceId}`);
  }
}

// ── Lifecycle Event Handling ────────────────────────────────────────

async function handleLifecycleEvent(notification: ChangeNotification): Promise<void> {
  const { subscriptionId, lifecycleEvent } = notification;

  const record: NotificationRecord = {
    receivedAt: new Date().toISOString(),
    subscriptionId,
    resource: notification.resource,
    changeType: `lifecycle:${lifecycleEvent}`,
    tenantId: notification.tenantId,
    processed: true,
    result: `Lifecycle event: ${lifecycleEvent}`,
  };

  logNotification(record);

  switch (lifecycleEvent) {
    case 'subscriptionRemoved':
      console.log(`[WEBHOOK] Subscription ${subscriptionId} was removed by Graph`);
      // Could auto-recreate here
      break;
    case 'reauthorizationRequired':
      console.log(`[WEBHOOK] Subscription ${subscriptionId} requires reauthorization`);
      // Could auto-renew here
      break;
    case 'missed':
      console.log(`[WEBHOOK] Missed notifications for subscription ${subscriptionId}`);
      // Could trigger a delta sync here
      break;
    default:
      console.log(`[WEBHOOK] Unknown lifecycle event: ${lifecycleEvent}`);
  }
}

// ── Resource Path Parsing ───────────────────────────────────────────

interface ParsedResource {
  type: 'transcript' | 'recording';
  userId: string;
  meetingId: string;
  resourceId: string;
}

/**
 * Parse a notification resource path to extract user ID, meeting ID,
 * and transcript/recording ID.
 *
 * Example paths:
 * - users/{userId}/onlineMeetings/{meetingId}/transcripts/{transcriptId}
 * - users/{userId}/onlineMeetings/{meetingId}/recordings/{recordingId}
 */
function parseResourcePath(resource: string): ParsedResource | null {
  // Transcript path
  const transcriptMatch = resource.match(
    /users\/([^/]+)\/onlineMeetings\/([^/]+)\/transcripts\/([^/]+)/
  );
  if (transcriptMatch) {
    return {
      type: 'transcript',
      userId: transcriptMatch[1],
      meetingId: transcriptMatch[2],
      resourceId: transcriptMatch[3],
    };
  }

  // Recording path
  const recordingMatch = resource.match(
    /users\/([^/]+)\/onlineMeetings\/([^/]+)\/recordings\/([^/]+)/
  );
  if (recordingMatch) {
    return {
      type: 'recording',
      userId: recordingMatch[1],
      meetingId: recordingMatch[2],
      resourceId: recordingMatch[3],
    };
  }

  return null;
}
