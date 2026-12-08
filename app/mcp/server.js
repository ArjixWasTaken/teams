'use strict';

const http = require('node:http');
const { Server } = require('@modelcontextprotocol/sdk/server/index.js');
const { StreamableHTTPServerTransport } = require('@modelcontextprotocol/sdk/server/streamableHttp.js');
const { AjvJsonSchemaValidator } = require('@modelcontextprotocol/sdk/validation/ajv');
const { ListToolsRequestSchema, CallToolRequestSchema, McpError, ErrorCode } = require('@modelcontextprotocol/sdk/types.js');
const path = require('node:path');
const { createTools, fromGraph, fail } = require('./tools');
const { CustomToolsFile, buildCustomTools } = require('./customTools');
const { NetworkCapture } = require('./networkCapture');

const DEFAULT_PORT = 28615;
const HOST = '127.0.0.1';
const ENDPOINT = '/mcp';
const MAX_BODY_BYTES = 1024 * 1024;

const INSTRUCTIONS = 'Controls the Microsoft Teams desktop app (Teams for Linux) the user is signed in to. '
	+ 'Call get_state first to see whether a call is connected or ringing and how the microphone and camera are set. '
	+ 'Call controls act on the account shown in the app window.';

/**
 * A Model Context Protocol server over Streamable HTTP, offering the Teams
 * controls of app/control and, when enabled, the Microsoft Graph tools.
 *
 * Built on the MCP SDK's low-level Server, because the tools' input schemas
 * are JSON Schema generated from the automation contract rather than zod.
 * Arguments are checked with the SDK's ajv validator before a tool runs.
 *
 * It listens on the loopback interface only and is stateless: each POST is
 * served by a fresh Server and transport that answer with JSON, with no
 * session id and no server-sent events. The transport's DNS rebinding
 * protection refuses a Host or Origin that is not this server.
 */
class McpServer {
	#httpServer = null;
	#builtins;
	#customFile;
	#getGraphApiClient;
	#customState = null;
	#merged = null;
	#customErrors = [];
	#capture;
	#ajv = new AjvJsonSchemaValidator();
	#validators = new Map();
	#port;
	#version;
	#logger;

	constructor({
		getControl, getGraphApiClient, getCaptureWebContents = null, config = {}, userDataPath = '.',
		version = '0.0.0', logger = console,
	} = {}) {
		this.#getGraphApiClient = getGraphApiClient;
		this.#capture = getCaptureWebContents ? new NetworkCapture({ getWebContents: getCaptureWebContents, logger }) : null;
		this.#customFile = config.graphApi?.enabled === true
			? new CustomToolsFile(config.mcp?.toolsFile || path.join(userDataPath, 'mcp-tools.json'))
			: null;
		this.#builtins = createTools({
			getControl, getGraphApiClient, config, capture: this.#capture,
			getCustomToolsReport: this.#customFile ? () => this.#customToolsReport() : null,
		});
		this.#port = config.mcp?.port ?? DEFAULT_PORT;
		this.#version = version;
		this.#logger = logger;
	}

	get port() {
		return this.#port;
	}

	/** @returns {Promise<boolean>} Whether the server is listening. */
	start() {
		if (this.#httpServer) return Promise.resolve(true);
		if (!Number.isInteger(this.#port) || this.#port < 1 || this.#port > 65535) {
			this.#logger.warn('[MCP] mcp.port must be an integer from 1 to 65535; MCP server not started');
			return Promise.resolve(false);
		}
		const httpServer = http.createServer((request, response) => {
			this.#handle(request, response).catch(() => {
				this.#logger.warn('[MCP] Request handling failed');
				if (!response.headersSent) response.writeHead(500).end();
				else response.destroy();
			});
		});
		this.#httpServer = httpServer;
		return new Promise((resolve) => {
			httpServer.once('error', (error) => {
				this.#httpServer = null;
				const reason = error.code === 'EADDRINUSE' ? 'the port is already in use' : 'it could not listen';
				this.#logger.warn(`[MCP] MCP server not started: ${reason}`, { port: this.#port, code: error.code });
				resolve(false);
			});
			httpServer.listen(this.#port, HOST, () => {
				this.#logger.info(`[MCP] Server listening on http://${HOST}:${this.#port}${ENDPOINT}`);
				resolve(true);
			});
		});
	}

	stop() {
		this.#capture?.stop();
		const httpServer = this.#httpServer;
		this.#httpServer = null;
		if (!httpServer) return;
		httpServer.close();
		httpServer.closeAllConnections?.();
	}

	async #handle(request, response) {
		const path = (request.url ?? '').split('?')[0];
		if (path !== ENDPOINT) return response.writeHead(404).end();
		if (request.method !== 'POST') {
			// Stateless: no server-initiated stream (GET) and no session to end (DELETE).
			return response.writeHead(405, { Allow: 'POST' }).end();
		}

		const server = this.#createServer();
		const transport = new StreamableHTTPServerTransport({
			sessionIdGenerator: undefined,
			enableJsonResponse: true,
			enableDnsRebindingProtection: true,
			allowedHosts: [`${HOST}:${this.#port}`, `localhost:${this.#port}`],
			allowedOrigins: [`http://${HOST}:${this.#port}`, `http://localhost:${this.#port}`],
			maxRequestBodySize: MAX_BODY_BYTES,
		});
		// The SDK's error messages can quote request headers, so only a fixed line is logged.
		transport.onerror = () => this.#logger.debug('[MCP] Request refused by the transport');
		response.on('close', () => {
			transport.close().catch(() => {});
			server.close().catch(() => {});
		});
		await server.connect(transport);
		await transport.handleRequest(request, response);
	}

	// Built-in tools plus the tools file, rebuilt only when the file changed.
	#currentTools() {
		if (!this.#customFile) return this.#builtins;
		const state = this.#customFile.read();
		if (state !== this.#customState || !this.#merged) {
			const { tools, errors } = buildCustomTools(state, {
				builtinNames: new Set(this.#builtins.keys()), getGraphApiClient: this.#getGraphApiClient, fromGraph, fail,
			});
			this.#customState = state;
			this.#customErrors = errors;
			this.#merged = new Map([...this.#builtins, ...tools]);
			if (errors.length) this.#logger.warn('[MCP] Some entries in the tools file were skipped', { count: errors.length });
		}
		return this.#merged;
	}

	#customToolsReport() {
		const tools = this.#currentTools();
		return {
			file: this.#customFile.path,
			exists: !this.#customState?.missing,
			loaded: [...tools.values()].filter((tool) => tool.custom).map(({ definition }) => definition.name),
			errors: this.#customErrors,
		};
	}

	#validatorFor(definition) {
		const key = `${definition.name}\n${JSON.stringify(definition.inputSchema)}`;
		let validate = this.#validators.get(key);
		if (!validate) {
			validate = this.#ajv.getValidator(definition.inputSchema);
			this.#validators.set(key, validate);
		}
		return validate;
	}

	#createServer() {
		const server = new Server(
			{ name: 'teams-for-linux', title: 'Teams for Linux', version: this.#version },
			{ capabilities: { tools: { listChanged: false } }, instructions: INSTRUCTIONS },
		);
		server.setRequestHandler(ListToolsRequestSchema, () => ({
			tools: [...this.#currentTools().values()].map(({ definition }) => definition),
		}));
		server.setRequestHandler(CallToolRequestSchema, ({ params }) => this.#callTool(params.name, params.arguments ?? {}));
		return server;
	}

	async #callTool(name, args) {
		const tool = this.#currentTools().get(name);
		if (!tool) throw new McpError(ErrorCode.InvalidParams, 'Unknown tool');

		// Invalid arguments are a tool result, not a protocol error, so the model can correct them.
		const { valid, errorMessage } = this.#validatorFor(tool.definition)(args);
		if (!valid) return { content: [{ type: 'text', text: `Invalid arguments: ${errorMessage}` }], isError: true };

		this.#logger.debug('[MCP] Tool call', { tool: name });
		try {
			return await tool.run(args);
		} catch (error) {
			this.#logger.warn('[MCP] Tool failed', { tool: name, code: error?.code ?? error?.name ?? 'unknown' });
			throw new McpError(ErrorCode.InternalError, 'Tool failed');
		}
	}
}

McpServer.DEFAULT_PORT = DEFAULT_PORT;

module.exports = McpServer;
