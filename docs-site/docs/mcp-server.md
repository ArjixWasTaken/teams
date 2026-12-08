# MCP Server

:::info Feature Status
This feature is **disabled by default**. You must explicitly enable it in your configuration.
:::

Teams for Linux can run a [Model Context Protocol](https://modelcontextprotocol.io) (MCP) server, so AI assistants and other MCP clients can control Teams and work with your calendar, people and chats through the app you are already signed in to. No separate Azure app registration or sign-in is needed: the Graph tools reuse the session Teams already holds (see [ADR-030](development/adr/030-graph-api-teams-session-token.md)).

## Enabling

Add this to your `config.json` and restart the app:

```json
{
  "mcp": {
    "enabled": true
  },
  "graphApi": {
    "enabled": true
  }
}
```

The server listens on `http://127.0.0.1:28615/mcp` using the Streamable HTTP transport. `graphApi.enabled` is only needed for the calendar, people, mail and chat tools; without it the server offers only the Teams controls.

| Option | Type | Default | Description |
|--------|------|---------|-------------|
| `mcp.enabled` | `boolean` | `false` | Start the MCP server |
| `mcp.port` | `number` | `28615` | TCP port on `127.0.0.1`. Give each separately launched profile its own port |

The default port, 28615, is not registered to any service with IANA and lies outside the ports operating systems hand out for outgoing connections. If something else already uses it, the app logs a warning, carries on without the MCP server, and you can choose another port.

## Connecting a client

Any MCP client that supports Streamable HTTP can connect to the URL. For example, with Claude Code:

```bash
claude mcp add --transport http teams http://127.0.0.1:28615/mcp
```

Or in a client's JSON configuration:

```json
{
  "mcpServers": {
    "teams": {
      "type": "http",
      "url": "http://127.0.0.1:28615/mcp"
    }
  }
}
```

## Tools

### Teams controls

These come from the [automation contract](automation-contract-generated.md), the same commands MQTT and D-Bus offer, and act on the account shown in the app window.

| Tool | Arguments | What it does |
|------|-----------|--------------|
| `get_state` | none | Presence, whether a call is connected or ringing, microphone, camera and screen sharing |
| `toggle_mute` | none | Toggle the microphone |
| `mute`, `unmute` | `force` (optional) | Mute or unmute; does nothing when already in that state |
| `toggle_video` | none | Toggle the camera |
| `toggle_hand_raise` | none | Raise or lower your hand |
| `leave_call` | none | Leave the current call |
| `accept_audio`, `accept_video`, `decline_call` | none | Answer or decline a ringing call |
| `set_status` | `status` | Set your presence: `available`, `busy`, `do_not_disturb`, `away`, `be_right_back` or `offline` |
| `reset_status` | none | Go back to the presence Teams works out itself |

A control tool returns `{ "dispatched": true }` when it acted, and `false` when there was nothing to do, such as muting a microphone that is already muted.

### Microsoft Graph tools

Listed only when `graphApi.enabled` is on, and they work once Teams has signed in.

| Tool | Arguments | What it does |
|------|-----------|--------------|
| `get_calendar` | `startDate`, `endDate` | Your events in a range of up to 366 days, recurring meetings expanded |
| `create_calendar_event` | `event` | Create an event from a Graph event resource; attendees get an invitation |
| `update_calendar_event` | `eventId`, `changes` | Change an event |
| `delete_calendar_event` | `eventId` | Delete an event; for a meeting you organise this cancels it |
| `get_profile` | none | Your name, email, job title and user id |
| `search_people` | `query`, `top` (optional) | Find people in your organisation |
| `send_chat_message` | `userId`, `message` | Send a message in your existing 1:1 chat with someone. Teams opens that chat in the window to find it |
| `list_mail` | `top`, `filter` (both optional) | Your newest mail, with a preview of each body |

Each tool carries MCP annotations (`readOnlyHint`, `destructiveHint`) that clients can use to decide what to confirm with you.

### Exploring and network capture

| Tool | What it does |
|------|--------------|
| `graph_get` | `GET` any Graph path, such as `/me/planner/tasks`, or an absolute URL on another Microsoft API with `resource`. A 401 or 403 means the Teams session's token lacks that permission. Needs `graphApi.enabled` |
| `network_capture_start` | Record the HTTP requests the Teams page makes, including the apps it embeds such as Planner, for up to `minutes` (15 by default). `hosts` limits which hosts are recorded, and `includeBodies` also keeps text response bodies |
| `network_capture_list`, `network_capture_get` | List what was recorded, and read one request in full |
| `network_capture_stop` | Stop recording; what was recorded stays readable until the next start |
| `mcp_tools_status` | Show the tools file, which custom tools loaded, and why any were skipped |

Capture uses the browser's DevTools protocol, so it cannot run while DevTools is open on the Teams page. It keeps recordings in memory only and never stores `Authorization` or cookie headers, token-like query parameters, or the bodies of sign-in requests.

## Custom tools

With `graphApi.enabled`, you can add tools without rebuilding the app by describing Microsoft API requests in a JSON file, `mcp-tools.json` in the app's config folder (`~/.config/teams-for-linux/mcp-tools.json`), or the path in `mcp.toolsFile`. The server reads the file again whenever it changes; reconnect your MCP client to see added tools.

```json
{
  "tools": [
    {
      "name": "get_planner_tasks",
      "description": "Planner tasks assigned to me",
      "inputSchema": { "type": "object", "properties": { "top": { "type": "integer" } } },
      "request": { "method": "GET", "path": "/me/planner/tasks", "query": { "$top": "{top}" } },
      "paginate": true
    },
    {
      "name": "complete_planner_task",
      "description": "Mark a Planner task as complete",
      "inputSchema": {
        "type": "object",
        "properties": { "id": { "type": "string" }, "etag": { "type": "string" } },
        "required": ["id", "etag"]
      },
      "request": {
        "method": "PATCH",
        "path": "/planner/tasks/{id}",
        "headers": { "If-Match": "{etag}" },
        "body": { "percentComplete": 100 }
      }
    }
  ]
}
```

| Field | Meaning |
|-------|---------|
| `name`, `description` | The tool's name (letters, digits, `_` and `-`) and what it does. A name a built-in tool already has is skipped |
| `inputSchema` | JSON Schema of the arguments; every `{placeholder}` must be one of its properties |
| `resource` | The API the token is for, `https://graph.microsoft.com` when left out. Requests may only go to this host |
| `request.method` | `GET` (the default), `POST`, `PATCH`, `PUT` or `DELETE` |
| `request.path` | Relative to `https://graph.microsoft.com/v1.0` (or the resource's origin), or an absolute URL on the resource's host. `{arg}` is URL-encoded |
| `request.query` | Query parameters. A value that is exactly `"{arg}"` is left out when the argument is not given |
| `request.headers` | Extra headers; `Authorization`, `Cookie` and `Host` may not be set |
| `request.body` | JSON body. A string that is exactly `"{arg}"` becomes the argument's value, of its own type; `{arg}` inside a longer string is substituted as text |
| `paginate` | For `GET`: follow `@odata.nextLink` and merge every page into `value` |
| `annotations` | MCP annotations; `readOnlyHint` defaults to true for `GET` and false otherwise |

Write `{{` and `}}` for literal braces. Entries with mistakes are skipped and the rest still load; `mcp_tools_status` lists what was skipped and why.

## Access

The server binds to `127.0.0.1` only, so other machines cannot reach it. There is no authentication: any program running on your computer can call every tool, in the same way any program on your session bus can use the [D-Bus interface](development/dbus-control.md). Requests whose `Host` or `Origin` header is not the server itself are refused, so a web page in your browser cannot reach it.

## Protocol details

The server is stateless: every `POST /mcp` carries one JSON-RPC message and gets a JSON reply. It issues no session id and offers no server-sent event stream, so `GET` and `DELETE` return `405`. It is built on the official MCP TypeScript SDK and supports the protocol versions that SDK supports (`2025-11-25` is the newest). It offers tools only, no resources or prompts. Clients must send `Accept: application/json, text/event-stream`, as the Streamable HTTP transport requires.

```bash
curl -s http://127.0.0.1:28615/mcp \
  -H 'Content-Type: application/json' -H 'Accept: application/json, text/event-stream' \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"get_state","arguments":{}}}'
```
