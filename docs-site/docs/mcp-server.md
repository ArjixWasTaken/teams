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

## Access

The server binds to `127.0.0.1` only, so other machines cannot reach it. There is no authentication: any program running on your computer can call every tool, in the same way any program on your session bus can use the [D-Bus interface](development/dbus-control.md). Requests whose `Host` or `Origin` header is not the server itself are refused, so a web page in your browser cannot reach it.

## Protocol details

The server is stateless: every `POST /mcp` carries one JSON-RPC message and gets a JSON reply. It issues no session id and offers no server-sent event stream, so `GET` and `DELETE` return `405`. It is built on the official MCP TypeScript SDK and supports the protocol versions that SDK supports (`2025-11-25` is the newest). It offers tools only, no resources or prompts. Clients must send `Accept: application/json, text/event-stream`, as the Streamable HTTP transport requires.

```bash
curl -s http://127.0.0.1:28615/mcp \
  -H 'Content-Type: application/json' -H 'Accept: application/json, text/event-stream' \
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"get_state","arguments":{}}}'
```
