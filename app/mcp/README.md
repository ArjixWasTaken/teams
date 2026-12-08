# MCP server

An opt-in [Model Context Protocol](https://modelcontextprotocol.io) server over Streamable HTTP, enabled with `mcp.enabled` and listening on `127.0.0.1:<mcp.port>` (default 28615) at `/mcp`. User guide: [docs-site/docs/mcp-server.md](../../docs-site/docs/mcp-server.md).

## Files

- `server.js`: `McpServer`, built on `@modelcontextprotocol/sdk`: the low-level `Server` (the tools' schemas are JSON Schema generated from the contract, not zod) with `StreamableHTTPServerTransport` in stateless JSON mode, a fresh pair per POST. The transport's DNS rebinding protection refuses a `Host` or `Origin` that is not this server, and tool arguments are checked with the SDK's ajv validator (`AjvJsonSchemaValidator`) before a tool runs. Only `POST /mcp` is served; `GET` and `DELETE` get `405`.
- `tools.js`: the tool list. The Teams controls are generated from `shared.commands` in `app/control/contract.js` and call `TeamsControlService`, so a command added to the contract becomes a tool. The Graph tools call `GraphApiClient` and are listed only when `graphApi.enabled` is on; `get_calendar` reuses the MQTT command's range check (`validateCalendarRange` in `app/mqtt/calendarCommand.js`).
- `customTools.js`: the tools file (`mcp.toolsFile`, default `<userData>/mcp-tools.json`). `CustomToolsFile.read()` re-parses it only when its modification time or size changes; each entry is checked against `DEFINITION_SCHEMA` and for undeclared placeholders, forbidden headers and name clashes, and the rest still load. `buildCustomTools()` turns entries into tools that call `GraphApiClient.makeRequest` (or `_collectAllPages` with `paginate`) with the entry's `resource`. Only listed when `graphApi.enabled` is on.
- `networkCapture.js`: `NetworkCapture` records the Teams page's HTTP requests through the DevTools protocol (`webContents.debugger`), auto-attaching to out-of-process iframes and workers. In memory only, a ring buffer of 1000 entries; credential headers, token-like query parameters and sign-in host bodies are never stored. It cannot use `session.webRequest`, whose `onBeforeRequest`, `onBeforeSendHeaders` and `onHeadersReceived` listeners `app/mainAppWindow` already holds.

## Wiring

`initializeMcpServer()` in `app/index.js` runs after `initializeDbusControl()`. It reuses the state and control services D-Bus created, or creates them itself when D-Bus is off or the platform is not Linux, so the MCP server works on every platform. The Graph client is resolved per call because it is created later in startup. The server rebuilds its tool list from the built-in tools and the tools file on each request, so an edited file takes effect without a restart; clients see new tools after reconnecting, because a stateless server cannot send `tools/list_changed`. The server is stopped on `will-quit`.

## Logging

Only fixed text, tool names and error codes are logged, never arguments or results, which can hold message text, people and calendar data. The transport's `onerror` messages quote request headers, so they are replaced with a fixed debug line.
