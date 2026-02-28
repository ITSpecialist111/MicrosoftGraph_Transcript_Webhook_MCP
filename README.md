# Transcripts Webhook MCP Server

An MCP server for managing Microsoft Graph webhook subscriptions for Teams meeting transcript and recording change notifications. Uses **application-level** (client credentials) authentication.

> **Companion to**: [Transcripts MCP Server](https://github.com/ITSpecialist111/MicrosoftGraph_Transcript_MCP) (delegated OBO auth) — the on-demand transcript retrieval server.

---

## Architecture

```
┌─────────────────────────────────────────┐
│  Transcripts Webhook MCP Server         │
│  Auth: Application (Client Credentials) │
│                                         │
│  POST /mcp ─────── MCP Protocol         │
│    Tools (8):                           │
│    • subscribe_to_transcripts           │
│    • subscribe_to_recordings            │
│    • list_subscriptions                 │
│    • renew_subscription                 │
│    • delete_subscription                │
│    • get_notification_log               │
│    • get_transcript_content             │
│    • get_recording_url                  │
│                                         │
│    Resources (5):                       │
│    • webhook://status                   │
│    • webhook://subscriptions/{id}       │
│    • webhook://notifications/{index}    │
│    • webhook://transcripts/{u}/{m}/{t}  │
│    • webhook://recordings/{u}/{m}/{r}   │
│                                         │
│  POST /notifications ─── Graph Webhook  │
│    • Validation handshake               │
│    • Notification processing            │
│    • Lifecycle event handling            │
│                                         │
│  GET /health ────── Health Check        │
└─────────────────┬───────────────────────┘
                  │
      ┌───────────┴──────────┐
      ▼                      ▼
┌──────────┐         ┌──────────────┐
│  Graph   │         │  Agent /     │
│  Webhooks│         │  Copilot     │
│  (push)  │         │  (pull MCP)  │
└──────────┘         └──────────────┘
```

### Delegated vs Application Auth

| | Transcripts MCP Server | This Webhook Server |
|--|------------------------|---------------------|
| **Auth flow** | Delegated OBO (user present) | App-only client credentials |
| **Identity** | Acts as the signed-in user | Acts as the application |
| **Scope** | Only the user's meetings | All users' meetings |
| **Use case** | On-demand retrieval | Event-driven automation |
| **Scaling** | Scale to 0 (on demand) | Always-on (webhook listener) |

---

## Tools

| Tool | Description |
|------|-------------|
| `subscribe_to_transcripts` | Create a webhook subscription for new transcript events across all users |
| `subscribe_to_recordings` | Create a webhook subscription for new recording events across all users |
| `list_subscriptions` | List all active webhook subscriptions (local + optional Graph API check) |
| `renew_subscription` | Extend a subscription's expiry before it lapses (~70h max lifetime) |
| `delete_subscription` | Remove a webhook subscription |
| `get_notification_log` | View recent notifications received with processing results |
| `get_transcript_content` | Fetch the full transcript (VTT format) for a specific meeting using userId, meetingId, and transcriptId from the notification log |
| `get_recording_url` | Get the time-limited download URL for a specific meeting recording using userId, meetingId, and recordingId from the notification log |

---

## Resources

MCP Resources provide structured, URI-addressable data that agents can read directly — complementing the tools above.

| Resource | URI | Description |
|----------|-----|-------------|
| **Server Status** | `webhook://status` | Live dashboard with health, active subscriptions, notification stats, and configuration |
| **Subscription Detail** | `webhook://subscriptions/{subscriptionId}` | Details for a specific tracked subscription (expiry, notification URL, remaining time) |
| **Notification Entry** | `webhook://notifications/{index}` | A specific notification by index (0 = newest) with all fields including transcript content |
| **Transcript Content** | `webhook://transcripts/{userId}/{meetingId}/{transcriptId}` | Full VTT transcript fetched live from Microsoft Graph |
| **Recording URL** | `webhook://recordings/{userId}/{meetingId}/{recordingId}` | Time-limited download URL fetched live from Microsoft Graph |

> **Note:** Resource templates are listed via `resources/templates/list` and support auto-completion of variables from the notification log.

---

## Scenarios & Use Cases

### 1. Automated Meeting Minutes

An AI agent monitors all Teams meetings across the organisation. When a transcript is created, it automatically fetches the content, generates a summary with action items, and posts it to a Teams channel or SharePoint site.

```
Meeting ends → Graph notification → auto-fetch transcript → agent summarises → posts to channel
```

**Tools used**: `subscribe_to_transcripts` → `get_notification_log` → `get_transcript_content`

### 2. Compliance & Record-Keeping

A compliance team needs an audit trail of all recorded meetings. The webhook server captures every recording event in real-time, and the agent periodically checks the log and archives recording URLs to a compliance system.

```
Recording created → Graph notification → agent retrieves download URL → archives to compliance store
```

**Tools used**: `subscribe_to_recordings` → `get_notification_log` → `get_recording_url`

### 3. Real-Time Meeting Intelligence Dashboard

A Copilot Studio agent connected to this MCP server provides a conversational interface for managers to ask questions like:
- *"Were there any meetings recorded today?"*
- *"Show me the transcript from the last project standup"*
- *"How many transcript notifications came in this week?"*

**Tools used**: `get_notification_log` → `get_transcript_content`

### 4. Meeting Sentiment & Topic Analysis

After each meeting, an agent fetches the transcript and runs sentiment analysis or topic extraction. Results are stored in a database for trend tracking — e.g. tracking how team morale shifts over sprint cycles.

```
Transcript notification → fetch VTT content → parse speakers & dialogue → analyse sentiment → store trends
```

**Tools used**: `subscribe_to_transcripts` → `get_transcript_content`

### 5. Automatic Follow-Up Emails

An agent watches for new transcripts, summarises the discussion, extracts action items and owners, then drafts follow-up emails to meeting participants.

```
Transcript created → fetch content → extract action items → draft & send follow-up email
```

**Tools used**: `get_notification_log` → `get_transcript_content`

### 6. Multi-Tenant Monitoring

An MSP or IT team deploys this server with application-level permissions to monitor meeting activity across the entire tenant — no individual user sign-in required. The always-on webhook listener ensures no events are missed, even outside business hours.

**Key advantage**: Application auth means the server operates independently of any user session.

### 7. Training & Knowledge Base

Automatically capture meeting transcripts from training sessions, onboarding calls, or customer demos. The agent fetches the transcript, cleans up the VTT format, and stores it as searchable documentation in a knowledge base.

```
Training meeting ends → transcript notification → fetch content → clean & index → add to knowledge base
```

**Tools used**: `subscribe_to_transcripts` → `get_transcript_content`

### 8. Subscription Health Monitoring

An agent periodically checks subscription status and automatically renews them before they expire (~70h max lifetime). If a subscription is removed by Graph, the agent detects the lifecycle event and re-creates it.

```
Agent on schedule → list_subscriptions (with Graph check) → renew if < 12h remaining → alert if missing
```

**Tools used**: `list_subscriptions` → `renew_subscription` → `subscribe_to_transcripts`

---

## Prerequisites

### Azure App Registration

Create a **separate** app registration (or add application permissions to an existing one):

1. Go to **Azure Portal** → **App registrations** → **New registration**
2. Name: `Transcripts Webhook MCP` (or similar)
3. Supported account types: **Accounts in this organizational directory only**

### Application Permissions

| Permission | Type | Why |
|-----------|------|-----|
| `OnlineMeetingTranscript.Read.All` | Application | Receive transcript created notifications |
| `OnlineMeetingRecording.Read.All` | Application | Receive recording created notifications |
| `OnlineMeetings.Read.All` | Application | Read meeting details for any user |

> **Important**: These are **application** permissions (not delegated). They require **admin consent**.

### Admin Consent

```bash
az ad app permission admin-consent --id <your-app-object-id>
```

### Client Secret

1. Go to **Certificates & secrets** → **New client secret**
2. Copy the secret value (you won't see it again)
3. Set it as `AZURE_CLIENT_SECRET` environment variable

---

## Environment Variables

| Variable | Required | Description |
|----------|----------|-------------|
| `AZURE_CLIENT_ID` | Yes | Application (client) ID from app registration |
| `AZURE_CLIENT_SECRET` | Yes | Client secret value |
| `AZURE_TENANT_ID` | Yes | Directory (tenant) ID |
| `NOTIFICATION_URL` | Recommended | Public HTTPS URL for webhook notifications (e.g. `https://your-app.azurecontainerapps.io/notifications`) |
| `PORT` | No | Server port (default: 8080) |

---

## Deployment

### Docker

```bash
docker build -t transcripts-webhook-mcp .
docker run -p 8080:8080 \
  -e AZURE_CLIENT_ID=your-client-id \
  -e AZURE_CLIENT_SECRET=your-secret \
  -e AZURE_TENANT_ID=your-tenant-id \
  -e NOTIFICATION_URL=https://your-app.example.com/notifications \
  transcripts-webhook-mcp
```

### Azure Container Apps

```bash
# Create ACR and build
az acr create -n <acr-name> -g <rg> --sku Basic --admin-enabled
az acr build -r <acr-name> -t transcripts-webhook-mcp:v1 .

# Create always-on container app (min replicas = 1)
az containerapp create \
  --name transcripts-webhook-mcp \
  --resource-group <rg> \
  --image <acr-name>.azurecr.io/transcripts-webhook-mcp:v1 \
  --target-port 8080 \
  --ingress external \
  --min-replicas 1 \
  --max-replicas 2 \
  --env-vars \
    AZURE_CLIENT_ID=<client-id> \
    AZURE_CLIENT_SECRET=secretref:client-secret \
    AZURE_TENANT_ID=<tenant-id> \
    NOTIFICATION_URL=https://<app-fqdn>/notifications
```

> **Note**: `--min-replicas 1` — this server must stay running to receive webhook notifications. Unlike the delegated MCP server which can scale to 0.

---

## How Webhooks Work

```
1. Agent calls subscribe_to_transcripts
     │
     ▼
2. Server POSTs to Graph /subscriptions
     │
     ▼
3. Graph POSTs to /notifications?validationToken=xxx
     │
     ▼
4. Server echoes validationToken → subscription confirmed
     │
     ▼
5. User creates a meeting transcript in Teams
     │
     ▼
6. Graph POSTs notification to /notifications
   {
     "subscriptionId": "...",
     "changeType": "created",
     "resource": "users/{userId}/onlineMeetings/{meetingId}/transcripts/{id}",
     "tenantId": "..."
   }
     │
     ▼
7. Server logs notification, extracts user/meeting/transcript IDs
8. Server auto-fetches transcript content (VTT) or recording URL
9. Agent can retrieve content on-demand via get_transcript_content / get_recording_url
```

### Subscription Lifecycle

- **Max lifetime**: ~4230 minutes (~70.5 hours) for online meeting resources
- **Renewal**: Must call `renew_subscription` before expiry
- **Lifecycle events**: Graph sends `reauthorizationRequired`, `subscriptionRemoved`, `missed` notifications

---

## Local Development

```bash
npm install
npm run build
npm start
```

For local testing, the notification URL must be publicly accessible. Use a tunnel like [ngrok](https://ngrok.com/) or [Azure Dev Tunnel](https://learn.microsoft.com/en-us/azure/developer/dev-tunnels/):

```bash
# Using dev tunnels
devtunnel create --allow-anonymous
devtunnel port create -p 8080
devtunnel host
# Use the tunnel URL as NOTIFICATION_URL
```

---

## Testing

### Health Check

```bash
curl http://localhost:8080/health
```

### MCP Tools (via curl)

All tools are called via `POST /mcp` using JSON-RPC 2.0 with SSE response format.

#### Subscribe to Transcripts

Creates a webhook subscription for transcript change notifications across all users.

```bash
# With defaults (uses server's NOTIFICATION_URL, 4200 min expiry)
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"subscribe_to_transcripts","arguments":{}}}'

# With custom options
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"subscribe_to_transcripts","arguments":{"notificationUrl":"https://your-app.example.com/notifications","expirationMinutes":4230,"clientState":"my-secret-state"}}}'
```

#### Subscribe to Recordings

Creates a webhook subscription for recording change notifications across all users.

```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"subscribe_to_recordings","arguments":{}}}'
```

#### List Subscriptions

Lists all active webhook subscriptions. Optionally verifies against Graph API.

```bash
# Local state only (fast)
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"list_subscriptions","arguments":{}}}'

# With Graph API verification (slower but more accurate)
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"list_subscriptions","arguments":{"includeGraphCheck":true}}}'
```

#### Renew Subscription

Extends a subscription's expiry. Must be called before the subscription lapses (~70h max lifetime).

```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"renew_subscription","arguments":{"subscriptionId":"YOUR-SUBSCRIPTION-ID"}}}'

# With custom expiry
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"renew_subscription","arguments":{"subscriptionId":"YOUR-SUBSCRIPTION-ID","expirationMinutes":4230}}}'
```

#### Delete Subscription

Removes a webhook subscription, stopping all future notifications.

```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"delete_subscription","arguments":{"subscriptionId":"YOUR-SUBSCRIPTION-ID"}}}'
```

#### Get Notification Log

View recent webhook notifications received by the server.

```bash
# Default (last 20 notifications)
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"get_notification_log","arguments":{}}}'

# Last 5 notifications
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"get_notification_log","arguments":{"limit":5}}}'
```

#### Get Transcript Content

Fetches the full transcript (VTT format) for a specific meeting. Use the userId, meetingId, and transcriptId from the notification log.

```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"get_transcript_content","arguments":{"userId":"USER-ID-FROM-LOG","meetingId":"MEETING-ID-FROM-LOG","transcriptId":"TRANSCRIPT-ID-FROM-LOG"}}}'
```

#### Get Recording URL

Gets the time-limited download URL for a specific meeting recording. Use the userId, meetingId, and recordingId from the notification log.

```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"get_recording_url","arguments":{"userId":"USER-ID-FROM-LOG","meetingId":"MEETING-ID-FROM-LOG","recordingId":"RECORDING-ID-FROM-LOG"}}}'
```

### MCP Resources (via curl)

**List static resources:**
```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"resources/list","params":{}}'
```

**List resource templates:**
```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"resources/templates/list","params":{}}'
```

**Read server status:**
```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"resources/read","params":{"uri":"webhook://status"}}'
```

**Read a specific subscription:**
```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"resources/read","params":{"uri":"webhook://subscriptions/SUBSCRIPTION-ID"}}'
```

**Read a notification by index (0 = newest):**
```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"resources/read","params":{"uri":"webhook://notifications/0"}}'
```

**Read a transcript:**
```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"resources/read","params":{"uri":"webhook://transcripts/USER-ID/MEETING-ID/TRANSCRIPT-ID"}}'
```

**Read a recording URL:**
```bash
curl -s -X POST http://localhost:8080/mcp \
  -H "Content-Type: application/json" \
  -H "Accept: application/json, text/event-stream" \
  -d '{"jsonrpc":"2.0","id":1,"method":"resources/read","params":{"uri":"webhook://recordings/USER-ID/MEETING-ID/RECORDING-ID"}}'
```

### Copilot Studio / Agent Prompts

If connected via Copilot Studio or another MCP-aware agent, use these natural language prompts:

| Prompt | Tool(s) Used |
|--------|-------------|
| "Subscribe to transcript notifications" | `subscribe_to_transcripts` |
| "Subscribe to recording notifications" | `subscribe_to_recordings` |
| "Show all active webhook subscriptions" | `list_subscriptions` |
| "Check if our subscriptions are still active in Graph" | `list_subscriptions` (with Graph check) |
| "Renew the transcript subscription" | `renew_subscription` |
| "Delete subscription `<id>`" | `delete_subscription` |
| "Check the notification log for recent activity" | `get_notification_log` |
| "Show me the last 5 notifications" | `get_notification_log` |
| "Get the full transcript for the latest notification" | `get_transcript_content` |
| "Fetch the transcript content for user X, meeting Y, transcript Z" | `get_transcript_content` |
| "Get the recording download URL from the latest notification" | `get_recording_url` |
| "Summarise the most recent meeting transcript" | `get_notification_log` → `get_transcript_content` |

> **Tip**: The agent will chain tools automatically — e.g. checking the notification log first, extracting IDs, then fetching transcript content.

### Webhook Validation (simulate Graph handshake)

```bash
curl -s -X POST "http://localhost:8080/notifications?validationToken=test-token-123"
# Should return: test-token-123
```

### Simulate Notification

```bash
curl -s -X POST http://localhost:8080/notifications \
  -H "Content-Type: application/json" \
  -d '{
    "value": [{
      "subscriptionId": "test-sub-id",
      "changeType": "created",
      "resource": "users/user-123/onlineMeetings/meeting-456/transcripts/transcript-789",
      "tenantId": "tenant-abc",
      "resourceData": {
        "@odata.type": "#microsoft.graph.callTranscript",
        "id": "transcript-789"
      }
    }]
  }'
# Should return: 202 Accepted
```

---

## Microsoft Documentation

- [Use the Microsoft Graph API to get change notifications](https://learn.microsoft.com/en-us/graph/api/resources/webhooks)
- [Create subscription](https://learn.microsoft.com/en-us/graph/api/subscription-post-subscriptions)
- [Change notifications for online meetings](https://learn.microsoft.com/en-us/graph/changenotifications-for-onlinemeeting)
- [Subscription resource type](https://learn.microsoft.com/en-us/graph/api/resources/subscription)

---

## Security Considerations

- **Application permissions are powerful** — they grant access to ALL users' meeting data
- Deploy with network isolation (VNet, private endpoints) where possible
- Use `clientState` in subscriptions to verify notification authenticity
- Store client secrets in Azure Key Vault, not environment variables in production
- Monitor the notification log for unexpected activity
- This server does NOT require or accept user bearer tokens — it uses its own app identity

---

## Disclaimer

This MCP server is an **independent open-source project** built as a community resource. It is based on the official [Microsoft Learn documentation for the Microsoft Graph API](https://learn.microsoft.com/en-us/graph/api/overview) and follows the publicly documented patterns for [change notifications](https://learn.microsoft.com/en-us/graph/api/resources/webhooks) and [online meeting transcripts/recordings](https://learn.microsoft.com/en-us/graph/changenotifications-for-onlinemeeting).

**This project is provided "as is", without warranty of any kind, express or implied.** The author(s) accept no liability for any damages, data loss, security incidents, or other issues arising from the use of this software. You are solely responsible for:

- Reviewing and understanding the code before deploying it in your environment
- Securing your Azure App Registration credentials and permissions
- Complying with your organisation's data governance and privacy policies
- Ensuring appropriate access controls when using application-level permissions that access all users' meeting data

This project is **not affiliated with, endorsed by, or supported by Microsoft**. Microsoft Graph, Microsoft Teams, Azure, and Copilot Studio are trademarks of Microsoft Corporation.

Use at your own risk. Always test in a non-production environment first.

---

## License

MIT
