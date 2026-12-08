# MCP server

An opt-in [Model Context Protocol](https://modelcontextprotocol.io) server over Streamable HTTP, enabled with `mcp.enabled` and listening on `127.0.0.1:<mcp.port>` (default 28615) at `/mcp`. User guide: [docs-site/docs/mcp-server.md](../../docs-site/docs/mcp-server.md).

## Files

- `server.js`: `McpServer`, built on `@modelcontextprotocol/sdk`: the low-level `Server` (the tools' schemas are JSON Schema generated from the contract, not zod) with `StreamableHTTPServerTransport` in stateless JSON mode, a fresh pair per POST. The transport's DNS rebinding protection refuses a `Host` or `Origin` that is not this server, and tool arguments are checked with the SDK's ajv validator (`AjvJsonSchemaValidator`) before a tool runs. Only `POST /mcp` is served; `GET` and `DELETE` get `405`.
- `tools.js`: the tool list. The Teams controls are generated from `shared.commands` in `app/control/contract.js` and call `TeamsControlService`, so a command added to the contract becomes a tool. The Graph tools call `GraphApiClient` and are listed only when `graphApi.enabled` is on; `get_calendar` reuses the MQTT command's range check (`validateCalendarRange` in `app/mqtt/calendarCommand.js`).

## Wiring

`initializeMcpServer()` in `app/index.js` runs after `initializeDbusControl()`. It reuses the state and control services D-Bus created, or creates them itself when D-Bus is off or the platform is not Linux, so the MCP server works on every platform. The Graph client is resolved per call because it is created later in startup. The server is stopped on `will-quit`.

## Logging

Only fixed text, tool names and error codes are logged, never arguments or results, which can hold message text, people and calendar data. The transport's `onerror` messages quote request headers, so they are replaced with a fixed debug line.
