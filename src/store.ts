/**
 * In-Memory Store for Subscription State & Notification Log
 *
 * Tracks active Graph webhook subscriptions and logs received
 * notifications. In production, replace with Azure Table Storage,
 * Cosmos DB, or Redis for persistence across restarts.
 */

// ── Types ───────────────────────────────────────────────────────────

export interface SubscriptionRecord {
  /** Graph subscription ID */
  id: string;
  /** The Graph resource being watched (e.g. communications/onlineMeetings/getAllTranscripts) */
  resource: string;
  /** When the subscription expires (ISO 8601) */
  expirationDateTime: string;
  /** When we created this subscription */
  createdAt: string;
  /** Human-readable label */
  label: string;
  /** The notification URL Graph will POST to */
  notificationUrl: string;
  /** Change types being watched */
  changeType: string;
}

export interface NotificationRecord {
  /** When we received the notification */
  receivedAt: string;
  /** The subscription ID that triggered it */
  subscriptionId: string;
  /** The Graph resource path from the notification */
  resource: string;
  /** The change type (created, updated, deleted) */
  changeType: string;
  /** The tenant ID from the notification */
  tenantId: string;
  /** Raw resource data if included */
  resourceData?: Record<string, unknown>;
  /** Whether we successfully processed it */
  processed: boolean;
  /** Processing result or error message */
  result?: string;
  /** Meeting subject (if fetched) */
  meetingSubject?: string;
  /** Transcript content in VTT format (if fetched) */
  transcriptContent?: string;
  /** Recording download URL (if fetched) */
  recordingUrl?: string;
  /** Parsed resource IDs */
  parsedIds?: {
    type: 'transcript' | 'recording';
    userId: string;
    meetingId: string;
    resourceId: string;
  };
}

// ── Store ───────────────────────────────────────────────────────────

const subscriptions = new Map<string, SubscriptionRecord>();
const notifications: NotificationRecord[] = [];
const MAX_NOTIFICATION_LOG = 100;

// ── Subscription Operations ─────────────────────────────────────────

export function addSubscription(record: SubscriptionRecord): void {
  subscriptions.set(record.id, record);
  console.log(`[STORE] Added subscription ${record.id} for ${record.resource}`);
}

export function removeSubscription(id: string): boolean {
  const existed = subscriptions.delete(id);
  if (existed) {
    console.log(`[STORE] Removed subscription ${id}`);
  }
  return existed;
}

export function getSubscription(id: string): SubscriptionRecord | undefined {
  return subscriptions.get(id);
}

export function getAllSubscriptions(): SubscriptionRecord[] {
  return Array.from(subscriptions.values());
}

export function updateSubscriptionExpiry(id: string, newExpiry: string): boolean {
  const sub = subscriptions.get(id);
  if (!sub) return false;
  sub.expirationDateTime = newExpiry;
  console.log(`[STORE] Updated subscription ${id} expiry to ${newExpiry}`);
  return true;
}

// ── Notification Log Operations ─────────────────────────────────────

export function logNotification(record: NotificationRecord): void {
  notifications.unshift(record); // newest first
  if (notifications.length > MAX_NOTIFICATION_LOG) {
    notifications.length = MAX_NOTIFICATION_LOG; // trim
  }
  console.log(`[STORE] Logged notification from subscription ${record.subscriptionId}`);
}

export function getNotifications(limit: number = 20): NotificationRecord[] {
  return notifications.slice(0, limit);
}

export function getNotificationCount(): number {
  return notifications.length;
}

// ── Stats ───────────────────────────────────────────────────────────

export function getStoreStats(): {
  activeSubscriptions: number;
  totalNotifications: number;
  oldestNotification?: string;
  newestNotification?: string;
} {
  return {
    activeSubscriptions: subscriptions.size,
    totalNotifications: notifications.length,
    oldestNotification: notifications.length > 0
      ? notifications[notifications.length - 1].receivedAt
      : undefined,
    newestNotification: notifications.length > 0
      ? notifications[0].receivedAt
      : undefined,
  };
}
