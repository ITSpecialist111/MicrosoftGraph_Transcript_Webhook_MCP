/**
 * Transcripts Webhook MCP Server
 *
 * An MCP server that manages Microsoft Graph webhook subscriptions for
 * Teams meeting transcript and recording change notifications.
 *
 * Uses application-level (client credentials) authentication — separate
 * from the delegated Transcripts MCP Server — to subscribe to events
 * across all users in the tenant.
 *
 * Architecture:
 * - POST /mcp              → MCP protocol (StreamableHTTP)
 * - POST /notifications    → Graph webhook notification receiver
 * - GET  /health           → Health check
 *
 * MCP Tools:
 * - subscribe_to_transcripts  → Create a webhook subscription for new transcripts
 * - subscribe_to_recordings   → Create a webhook subscription for new recordings
 * - list_subscriptions        → List all active webhook subscriptions
 * - renew_subscription        → Extend subscription expiry
 * - delete_subscription       → Remove a webhook subscription
 * - get_notification_log      → View recent notifications received
 * - get_transcript_content    → Fetch full transcript (VTT) from Graph
 * - get_recording_url         → Get recording download URL from Graph
 *
 * MCP Resources:
 * - webhook://status                                              → Server status dashboard
 * - webhook://subscriptions/{subscriptionId}                      → Subscription details
 * - webhook://notifications/{index}                               → Notification by index
 * - webhook://transcripts/{userId}/{meetingId}/{transcriptId}     → Transcript content (VTT)
 * - webhook://recordings/{userId}/{meetingId}/{recordingId}       → Recording download URL
 */

import express from 'express';
import { McpServer, ResourceTemplate } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/streamableHttp.js';
import { z } from 'zod';

import { getAppToken } from './auth';
import {
  createSubscription,
  renewSubscription,
  deleteSubscription as deleteGraphSubscription,
  listGraphSubscriptions,
  getTranscriptContent,
  getRecordingContentUrl,
  getMeetingDetails,
  SUBSCRIPTION_RESOURCES,
  calculateExpiry,
} from './graph';
import {
  addSubscription,
  removeSubscription,
  getAllSubscriptions,
  getSubscription,
  updateSubscriptionExpiry,
  getNotifications,
  getStoreStats,
  SubscriptionRecord,
} from './store';
import { handleNotification } from './notifications';

// ── Configuration ───────────────────────────────────────────────────

const PORT = parseInt(process.env.PORT || '8080', 10);
const NOTIFICATION_URL = process.env.NOTIFICATION_URL || '';

// ── Express App ─────────────────────────────────────────────────────

const app = express();
app.use(express.json());

// ── Health Check ────────────────────────────────────────────────────

app.get('/health', (_req, res) => {
  const stats = getStoreStats();
  res.json({
    status: 'healthy',
    service: 'transcripts-webhook-mcp-server',
    authMode: 'application (client credentials)',
    timestamp: new Date().toISOString(),
    notificationUrl: NOTIFICATION_URL || '(not configured)',
    ...stats,
  });
});

// ── Webhook Notification Endpoint ───────────────────────────────────

app.post('/notifications', handleNotification);

// ── MCP Server Setup ────────────────────────────────────────────────

function createMcpServer(): McpServer {
  const mcp = new McpServer({
    name: 'Transcripts Webhook MCP Server',
    version: '1.0.0',
  });

  // ── Tool: subscribe_to_transcripts ────────────────────────────

  // @ts-expect-error TS2589 — MCP SDK deep Zod type inference
  mcp.tool(
    'subscribe_to_transcripts',
    'Create a Graph webhook subscription to receive notifications when any Teams meeting transcript is created in the tenant. Requires application-level OnlineMeetingTranscript.Read.All permission.',
    {
      notificationUrl: z
        .string()
        .url()
        .optional()
        .describe(
          'The HTTPS URL where Graph will send notifications. Defaults to the server\'s configured NOTIFICATION_URL.'
        ),
      expirationMinutes: z
        .number()
        .min(60)
        .max(4230)
        .optional()
        .describe(
          'Subscription lifetime in minutes (max 4230 = ~70 hours). Default: 4200.'
        ),
      clientState: z
        .string()
        .max(128)
        .optional()
        .describe(
          'Optional secret value included in each notification for verification.'
        ),
    },
    async (args) => {
      return handleSubscriptionCreate(
        'allTranscripts',
        'All Transcripts',
        args.notificationUrl,
        args.expirationMinutes,
        args.clientState
      );
    }
  );

  // ── Tool: subscribe_to_recordings ─────────────────────────────

  mcp.tool(
    'subscribe_to_recordings',
    'Create a Graph webhook subscription to receive notifications when any Teams meeting recording is created in the tenant. Requires application-level OnlineMeetingRecording.Read.All permission.',
    {
      notificationUrl: z
        .string()
        .url()
        .optional()
        .describe(
          'The HTTPS URL where Graph will send notifications. Defaults to the server\'s configured NOTIFICATION_URL.'
        ),
      expirationMinutes: z
        .number()
        .min(60)
        .max(4230)
        .optional()
        .describe(
          'Subscription lifetime in minutes (max 4230 = ~70 hours). Default: 4200.'
        ),
      clientState: z
        .string()
        .max(128)
        .optional()
        .describe(
          'Optional secret value included in each notification for verification.'
        ),
    },
    async (args) => {
      return handleSubscriptionCreate(
        'allRecordings',
        'All Recordings',
        args.notificationUrl,
        args.expirationMinutes,
        args.clientState
      );
    }
  );

  // ── Tool: list_subscriptions ──────────────────────────────────

  mcp.tool(
    'list_subscriptions',
    'List all active Graph webhook subscriptions managed by this server. Shows subscription IDs, resources, expiry times, and notification URLs.',
    {
      includeGraphCheck: z
        .boolean()
        .optional()
        .describe(
          'If true, also queries Graph API to verify subscriptions are still active (slower but more accurate). Default: false.'
        ),
    },
    async (args) => {
      try {
        const localSubs = getAllSubscriptions();

        let graphSubs: string | null = null;
        if (args.includeGraphCheck) {
          try {
            const subs = await listGraphSubscriptions();
            graphSubs = subs
              .map(
                (s) =>
                  `  - ${s.id} | ${s.resource} | expires ${s.expirationDateTime}`
              )
              .join('\n');
          } catch (err) {
            graphSubs = `  (Error checking Graph: ${err instanceof Error ? err.message : err})`;
          }
        }

        if (localSubs.length === 0 && !graphSubs) {
          return {
            content: [
              {
                type: 'text' as const,
                text: 'No active subscriptions. Use `subscribe_to_transcripts` or `subscribe_to_recordings` to create one.',
              },
            ],
          };
        }

        const lines: string[] = ['## Active Webhook Subscriptions\n'];

        if (localSubs.length > 0) {
          lines.push('### Tracked by this server:\n');
          for (const sub of localSubs) {
            const expiresIn = getTimeUntilExpiry(sub.expirationDateTime);
            lines.push(`**${sub.label}**`);
            lines.push(`  ID: ${sub.id}`);
            lines.push(`  Resource: ${sub.resource}`);
            lines.push(`  Notification URL: ${sub.notificationUrl}`);
            lines.push(`  Expires: ${sub.expirationDateTime} (${expiresIn})`);
            lines.push(`  Created: ${sub.createdAt}`);
            lines.push(`  Change type: ${sub.changeType}`);
            lines.push('');
          }
        }

        if (graphSubs) {
          lines.push('### From Graph API:\n');
          lines.push(graphSubs);
        }

        const stats = getStoreStats();
        lines.push(`\n---\nTotal notifications received: ${stats.totalNotifications}`);

        return {
          content: [{ type: 'text' as const, text: lines.join('\n') }],
        };
      } catch (err) {
        return {
          content: [
            {
              type: 'text' as const,
              text: `Error listing subscriptions: ${err instanceof Error ? err.message : err}`,
            },
          ],
          isError: true,
        };
      }
    }
  );

  // ── Tool: renew_subscription ──────────────────────────────────

  // @ts-expect-error TS2589 — MCP SDK deep Zod type inference
  mcp.tool(
    'renew_subscription',
    'Renew (extend) an existing webhook subscription before it expires. Subscriptions have a maximum lifetime of ~70 hours and must be renewed periodically.',
    {
      subscriptionId: z
        .string()
        .describe('The subscription ID to renew.'),
      expirationMinutes: z
        .number()
        .min(60)
        .max(4230)
        .optional()
        .describe(
          'New lifetime in minutes from now (max 4230). Default: 4200.'
        ),
    },
    async (args) => {
      try {
        const result = await renewSubscription(
          args.subscriptionId,
          args.expirationMinutes || 4200
        );

        updateSubscriptionExpiry(
          args.subscriptionId,
          result.expirationDateTime
        );

        return {
          content: [
            {
              type: 'text' as const,
              text: `Subscription **${args.subscriptionId}** renewed successfully.\n\nNew expiry: ${result.expirationDateTime} (${getTimeUntilExpiry(result.expirationDateTime)})`,
            },
          ],
        };
      } catch (err) {
        return {
          content: [
            {
              type: 'text' as const,
              text: `Error renewing subscription: ${err instanceof Error ? err.message : err}`,
            },
          ],
          isError: true,
        };
      }
    }
  );

  // ── Tool: delete_subscription ─────────────────────────────────

  mcp.tool(
    'delete_subscription',
    'Delete a webhook subscription, stopping all future notifications for that resource.',
    {
      subscriptionId: z
        .string()
        .describe('The subscription ID to delete.'),
    },
    async (args) => {
      try {
        await deleteGraphSubscription(args.subscriptionId);
        removeSubscription(args.subscriptionId);

        return {
          content: [
            {
              type: 'text' as const,
              text: `Subscription **${args.subscriptionId}** deleted successfully. No further notifications will be received for this subscription.`,
            },
          ],
        };
      } catch (err) {
        // If Graph returns 404, the subscription was already gone
        const errMsg = err instanceof Error ? err.message : String(err);
        if (errMsg.includes('404')) {
          removeSubscription(args.subscriptionId);
          return {
            content: [
              {
                type: 'text' as const,
                text: `Subscription **${args.subscriptionId}** was already deleted from Graph. Removed from local tracking.`,
              },
            ],
          };
        }

        return {
          content: [
            {
              type: 'text' as const,
              text: `Error deleting subscription: ${errMsg}`,
            },
          ],
          isError: true,
        };
      }
    }
  );

  // ── Tool: get_notification_log ────────────────────────────────

  mcp.tool(
    'get_notification_log',
    'View the most recent webhook notifications received by this server. Shows notification details including resource type, change type, and processing result.',
    {
      limit: z
        .number()
        .min(1)
        .max(50)
        .optional()
        .describe('Number of recent notifications to return. Default: 20.'),
    },
    async (args) => {
      const limit = args.limit || 20;
      const records = getNotifications(limit);
      const stats = getStoreStats();

      if (records.length === 0) {
        return {
          content: [
            {
              type: 'text' as const,
              text: 'No notifications received yet. Create a subscription and wait for a meeting transcript or recording to be created.',
            },
          ],
        };
      }

      const lines: string[] = [
        `## Notification Log (${records.length} of ${stats.totalNotifications} total)\n`,
      ];

      for (const rec of records) {
        lines.push(`**${rec.receivedAt}** — ${rec.changeType}`);
        lines.push(`  Subscription: ${rec.subscriptionId}`);
        lines.push(`  Resource: ${rec.resource}`);
        lines.push(`  Tenant: ${rec.tenantId}`);
        if (rec.meetingSubject) {
          lines.push(`  Meeting: ${rec.meetingSubject}`);
        }
        lines.push(`  Processed: ${rec.processed ? 'Yes' : 'No'}`);
        if (rec.result) {
          lines.push(`  Result: ${rec.result}`);
        }
        if (rec.transcriptContent) {
          const preview = rec.transcriptContent.substring(0, 500);
          lines.push(`  Transcript preview: ${preview}${rec.transcriptContent.length > 500 ? '...' : ''}`);
        }
        if (rec.recordingUrl) {
          lines.push(`  Recording URL: ${rec.recordingUrl}`);
        }
        lines.push('');
      }

      return {
        content: [{ type: 'text' as const, text: lines.join('\n') }],
      };
    }
  );

  // ── Tool: get_transcript_content ──────────────────────────────

  mcp.tool(
    'get_transcript_content',
    'Fetch the full transcript content (VTT format) for a specific meeting transcript. Use the user ID, meeting ID, and transcript ID from the notification log.',
    {
      userId: z
        .string()
        .describe('The user ID (from the notification resource path).'),
      meetingId: z
        .string()
        .describe('The online meeting ID.'),
      transcriptId: z
        .string()
        .describe('The transcript ID.'),
    },
    async (args) => {
      try {
        const [content, meeting] = await Promise.all([
          getTranscriptContent(args.userId, args.meetingId, args.transcriptId),
          getMeetingDetails(args.userId, args.meetingId).catch(() => ({
            subject: 'Unknown',
            startDateTime: '',
            endDateTime: '',
          })),
        ]);

        return {
          content: [
            {
              type: 'text' as const,
              text: [
                `## Transcript Content\n`,
                `**Meeting:** ${meeting.subject}`,
                `**Start:** ${meeting.startDateTime}`,
                `**End:** ${meeting.endDateTime}`,
                `**Length:** ${content.length} characters`,
                '',
                '---',
                '',
                content,
              ].join('\n'),
            },
          ],
        };
      } catch (err) {
        return {
          content: [
            {
              type: 'text' as const,
              text: `Error fetching transcript: ${err instanceof Error ? err.message : err}`,
            },
          ],
          isError: true,
        };
      }
    }
  );

  // ── Tool: get_recording_url ───────────────────────────────────

  mcp.tool(
    'get_recording_url',
    'Get the download URL for a specific meeting recording. Use the user ID, meeting ID, and recording ID from the notification log.',
    {
      userId: z
        .string()
        .describe('The user ID (from the notification resource path).'),
      meetingId: z
        .string()
        .describe('The online meeting ID.'),
      recordingId: z
        .string()
        .describe('The recording ID.'),
    },
    async (args) => {
      try {
        const [url, meeting] = await Promise.all([
          getRecordingContentUrl(args.userId, args.meetingId, args.recordingId),
          getMeetingDetails(args.userId, args.meetingId).catch(() => ({
            subject: 'Unknown',
            startDateTime: '',
            endDateTime: '',
          })),
        ]);

        return {
          content: [
            {
              type: 'text' as const,
              text: `## Recording Download\n\n**Meeting:** ${meeting.subject}\n**Download URL:** ${url}\n\n> Note: This URL is time-limited. Download promptly.`,
            },
          ],
        };
      } catch (err) {
        return {
          content: [
            {
              type: 'text' as const,
              text: `Error fetching recording URL: ${err instanceof Error ? err.message : err}`,
            },
          ],
          isError: true,
        };
      }
    }
  );

  // ══════════════════════════════════════════════════════════════════
  // MCP Resources
  // ══════════════════════════════════════════════════════════════════

  // ── Resource: webhook://status ────────────────────────────────
  // Static resource — server health dashboard with subscription
  // and notification stats. Always available.

  mcp.resource(
    'server_status',
    'webhook://status',
    {
      description:
        'Live server status dashboard showing health, active webhook subscriptions, notification statistics, and configuration.',
      mimeType: 'application/json',
    },
    async () => {
      const stats = getStoreStats();
      const subs = getAllSubscriptions();

      const status = {
        status: 'healthy',
        service: 'transcripts-webhook-mcp-server',
        authMode: 'application (client credentials)',
        timestamp: new Date().toISOString(),
        notificationUrl: NOTIFICATION_URL || '(not configured)',
        activeSubscriptions: subs.map((s) => ({
          id: s.id,
          resource: s.resource,
          label: s.label,
          expirationDateTime: s.expirationDateTime,
          remainingTime: getTimeUntilExpiry(s.expirationDateTime),
        })),
        notifications: {
          total: stats.totalNotifications,
          oldest: stats.oldestNotification,
          newest: stats.newestNotification,
        },
      };

      return {
        contents: [
          {
            uri: 'webhook://status',
            mimeType: 'application/json',
            text: JSON.stringify(status, null, 2),
          },
        ],
      };
    }
  );

  // ── Resource Template: webhook://subscriptions/{subscriptionId} ─
  // Dynamic resource — details for a specific tracked subscription.

  mcp.resource(
    'subscription_detail',
    new ResourceTemplate('webhook://subscriptions/{subscriptionId}', {
      list: async () => {
        const subs = getAllSubscriptions();
        return {
          resources: subs.map((s) => ({
            uri: `webhook://subscriptions/${s.id}`,
            name: s.label,
            description: `${s.resource} — expires ${s.expirationDateTime}`,
            mimeType: 'application/json',
          })),
        };
      },
    }),
    {
      description:
        'Details for a specific webhook subscription including resource, expiry, notification URL, and time remaining.',
      mimeType: 'application/json',
    },
    async (uri, { subscriptionId }) => {
      const sub = getSubscription(subscriptionId as string);
      if (!sub) {
        return {
          contents: [
            {
              uri: uri.href,
              mimeType: 'application/json',
              text: JSON.stringify({ error: `Subscription ${subscriptionId} not found` }),
            },
          ],
        };
      }

      return {
        contents: [
          {
            uri: uri.href,
            mimeType: 'application/json',
            text: JSON.stringify(
              {
                ...sub,
                remainingTime: getTimeUntilExpiry(sub.expirationDateTime),
              },
              null,
              2
            ),
          },
        ],
      };
    }
  );

  // ── Resource Template: webhook://notifications/{index} ────────
  // Dynamic resource — a specific notification by index (0 = newest).

  mcp.resource(
    'notification_entry',
    new ResourceTemplate('webhook://notifications/{index}', {
      list: async () => {
        const records = getNotifications(20);
        return {
          resources: records.map((r, i) => ({
            uri: `webhook://notifications/${i}`,
            name: `Notification ${i}`,
            description: `${r.changeType} — ${r.receivedAt}${r.meetingSubject ? ' — ' + r.meetingSubject : ''}`,
            mimeType: 'application/json',
          })),
        };
      },
    }),
    {
      description:
        'A specific webhook notification by index (0 = most recent). Includes resource path, change type, meeting subject, transcript content or recording URL if available.',
      mimeType: 'application/json',
    },
    async (uri, { index }) => {
      const idx = parseInt(index as string, 10);
      const records = getNotifications(idx + 1);
      const record = records[idx];

      if (!record) {
        return {
          contents: [
            {
              uri: uri.href,
              mimeType: 'application/json',
              text: JSON.stringify({ error: `Notification at index ${index} not found` }),
            },
          ],
        };
      }

      return {
        contents: [
          {
            uri: uri.href,
            mimeType: 'application/json',
            text: JSON.stringify(record, null, 2),
          },
        ],
      };
    }
  );

  // ── Resource Template: webhook://transcripts/{userId}/{meetingId}/{transcriptId}
  // Dynamic resource — fetches transcript content from Graph on read.

  mcp.resource(
    'transcript_content',
    new ResourceTemplate(
      'webhook://transcripts/{userId}/{meetingId}/{transcriptId}',
      {
        list: async () => {
          // List notifications that have parsed transcript IDs
          const records = getNotifications(50);
          const transcripts = records.filter(
            (r) => r.parsedIds?.type === 'transcript'
          );
          return {
            resources: transcripts.map((r) => ({
              uri: `webhook://transcripts/${r.parsedIds!.userId}/${r.parsedIds!.meetingId}/${r.parsedIds!.resourceId}`,
              name: r.meetingSubject || 'Meeting Transcript',
              description: `Transcript received ${r.receivedAt}`,
              mimeType: 'text/vtt',
            })),
          };
        },
      }
    ),
    {
      description:
        'Full transcript content (VTT format) for a Teams meeting. Fetched live from Microsoft Graph using user ID, meeting ID, and transcript ID.',
      mimeType: 'text/vtt',
    },
    async (uri, { userId, meetingId, transcriptId }) => {
      try {
        const content = await getTranscriptContent(
          userId as string,
          meetingId as string,
          transcriptId as string
        );

        return {
          contents: [
            {
              uri: uri.href,
              mimeType: 'text/vtt',
              text: content,
            },
          ],
        };
      } catch (err) {
        return {
          contents: [
            {
              uri: uri.href,
              mimeType: 'text/plain',
              text: `Error fetching transcript: ${err instanceof Error ? err.message : err}`,
            },
          ],
        };
      }
    }
  );

  // ── Resource Template: webhook://recordings/{userId}/{meetingId}/{recordingId}
  // Dynamic resource — fetches recording download URL from Graph on read.

  mcp.resource(
    'recording_url',
    new ResourceTemplate(
      'webhook://recordings/{userId}/{meetingId}/{recordingId}',
      {
        list: async () => {
          // List notifications that have parsed recording IDs
          const records = getNotifications(50);
          const recordings = records.filter(
            (r) => r.parsedIds?.type === 'recording'
          );
          return {
            resources: recordings.map((r) => ({
              uri: `webhook://recordings/${r.parsedIds!.userId}/${r.parsedIds!.meetingId}/${r.parsedIds!.resourceId}`,
              name: r.meetingSubject || 'Meeting Recording',
              description: `Recording received ${r.receivedAt}`,
              mimeType: 'application/json',
            })),
          };
        },
      }
    ),
    {
      description:
        'Time-limited download URL for a Teams meeting recording. Fetched live from Microsoft Graph. Download promptly as the URL expires.',
      mimeType: 'application/json',
    },
    async (uri, { userId, meetingId, recordingId }) => {
      try {
        const downloadUrl = await getRecordingContentUrl(
          userId as string,
          meetingId as string,
          recordingId as string
        );

        return {
          contents: [
            {
              uri: uri.href,
              mimeType: 'application/json',
              text: JSON.stringify({ downloadUrl, note: 'URL is time-limited. Download promptly.' }, null, 2),
            },
          ],
        };
      } catch (err) {
        return {
          contents: [
            {
              uri: uri.href,
              mimeType: 'text/plain',
              text: `Error fetching recording URL: ${err instanceof Error ? err.message : err}`,
            },
          ],
        };
      }
    }
  );

  return mcp;
}

// ── Subscription Creation Helper ────────────────────────────────────

async function handleSubscriptionCreate(
  resourceKey: 'allTranscripts' | 'allRecordings',
  label: string,
  notificationUrl?: string,
  expirationMinutes?: number,
  clientState?: string
): Promise<{ content: Array<{ type: 'text'; text: string }>; isError?: boolean }> {
  const url = notificationUrl || NOTIFICATION_URL;

  if (!url) {
    return {
      content: [
        {
          type: 'text' as const,
          text: 'Error: No notification URL provided. Either pass `notificationUrl` or set the `NOTIFICATION_URL` environment variable on the server.',
        },
      ],
      isError: true,
    };
  }

  try {
    // Verify we can get an app token first
    await getAppToken();

    const resource = SUBSCRIPTION_RESOURCES[resourceKey];
    const result = await createSubscription(
      resource,
      url,
      clientState,
      expirationMinutes || 4200
    );

    // Track locally
    const record: SubscriptionRecord = {
      id: result.id,
      resource: result.resource,
      expirationDateTime: result.expirationDateTime,
      createdAt: new Date().toISOString(),
      label,
      notificationUrl: result.notificationUrl,
      changeType: result.changeType,
    };
    addSubscription(record);

    const expiresIn = getTimeUntilExpiry(result.expirationDateTime);

    return {
      content: [
        {
          type: 'text' as const,
          text: [
            `Webhook subscription created successfully!\n`,
            `**ID:** ${result.id}`,
            `**Resource:** ${result.resource}`,
            `**Change type:** ${result.changeType}`,
            `**Notification URL:** ${result.notificationUrl}`,
            `**Expires:** ${result.expirationDateTime} (${expiresIn})`,
            '',
            `Graph will now POST to ${url} whenever a new ${label.toLowerCase()} is created for any meeting in the tenant.`,
            '',
            `> **Reminder:** Renew this subscription before it expires using \`renew_subscription\` with ID \`${result.id}\`.`,
          ].join('\n'),
        },
      ],
    };
  } catch (err) {
    const errMsg = err instanceof Error ? err.message : String(err);

    let help = '';
    if (errMsg.includes('403') || errMsg.includes('Authorization')) {
      help =
        '\n\n**Likely cause:** The app registration is missing application-level permissions. Ensure `OnlineMeetingTranscript.Read.All` and/or `OnlineMeetingRecording.Read.All` are granted with admin consent.';
    } else if (errMsg.includes('InvalidRequest') || errMsg.includes('notificationUrl')) {
      help =
        '\n\n**Likely cause:** The notification URL must be a valid, publicly accessible HTTPS endpoint. Graph validates it by sending a POST with a `validationToken` query parameter.';
    }

    return {
      content: [
        {
          type: 'text' as const,
          text: `Error creating subscription: ${errMsg}${help}`,
        },
      ],
      isError: true,
    };
  }
}

// ── Utility ─────────────────────────────────────────────────────────

function getTimeUntilExpiry(expirationDateTime: string): string {
  const now = Date.now();
  const expiry = new Date(expirationDateTime).getTime();
  const diff = expiry - now;

  if (diff <= 0) return 'EXPIRED';

  const hours = Math.floor(diff / (1000 * 60 * 60));
  const minutes = Math.floor((diff % (1000 * 60 * 60)) / (1000 * 60));

  if (hours > 0) return `${hours}h ${minutes}m remaining`;
  return `${minutes}m remaining`;
}

// ── MCP Transport Setup ─────────────────────────────────────────────

app.post('/mcp', async (req, res) => {
  try {
    const server = createMcpServer();
    const transport = new StreamableHTTPServerTransport({
      sessionIdGenerator: undefined, // stateless
    });

    res.on('close', () => {
      transport.close().catch(console.error);
      server.close().catch(console.error);
    });

    await server.connect(transport);
    await transport.handleRequest(req, res, req.body);
  } catch (err) {
    console.error('[MCP] Error handling request:', err);
    if (!res.headersSent) {
      res.status(500).json({
        jsonrpc: '2.0',
        error: { code: -32603, message: 'Internal server error' },
        id: null,
      });
    }
  }
});

// Handle unsupported MCP methods
app.get('/mcp', (_req, res) => {
  res.writeHead(405).end(JSON.stringify({
    jsonrpc: '2.0',
    error: { code: -32000, message: 'Method not allowed. Use POST for MCP requests.' },
    id: null,
  }));
});

app.delete('/mcp', (_req, res) => {
  res.writeHead(405).end(JSON.stringify({
    jsonrpc: '2.0',
    error: { code: -32000, message: 'Method not allowed. Stateless server — no sessions to delete.' },
    id: null,
  }));
});

// ── Start Server ────────────────────────────────────────────────────

app.listen(PORT, () => {
  console.log('════════════════════════════════════════════════════════════');
  console.log('  Transcripts Webhook MCP Server');
  console.log('  Auth: Application (Client Credentials)');
  console.log(`  MCP endpoint:          POST http://localhost:${PORT}/mcp`);
  console.log(`  Webhook endpoint:      POST http://localhost:${PORT}/notifications`);
  console.log(`  Health check:          GET  http://localhost:${PORT}/health`);
  console.log(`  Notification URL:      ${NOTIFICATION_URL || '(not configured — pass via tool args)'}`);
  console.log('════════════════════════════════════════════════════════════');
});
