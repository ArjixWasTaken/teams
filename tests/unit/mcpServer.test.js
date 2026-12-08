'use strict';

const { describe, it, before, after } = require('node:test');
const assert = require('node:assert/strict');
const http = require('node:http');

const McpServer = require('../../app/mcp/server');
const { LATEST_PROTOCOL_VERSION } = require('@modelcontextprotocol/sdk/types.js');
const { shared } = require('../../app/control/contract');
const options = require('../../app/config/options');

const quietLogger = { info() {}, warn() {}, debug() {} };

function request(port, { method = 'POST', body, headers = {} } = {}) {
	return new Promise((resolve, reject) => {
		const payload = body === undefined ? undefined : (typeof body === 'string' ? body : JSON.stringify(body));
		const req = http.request({
			host: '127.0.0.1', port, path: headers.path ?? '/mcp', method,
			headers: {
				'Content-Type': 'application/json',
				Accept: 'application/json, text/event-stream',
				...(payload && { 'Content-Length': Buffer.byteLength(payload) }),
				...Object.fromEntries(Object.entries(headers).filter(([key]) => key !== 'path')),
			},
		}, (res) => {
			let data = '';
			res.on('data', (chunk) => { data += chunk; });
			res.on('end', () => resolve({ status: res.statusCode, headers: res.headers, body: data ? JSON.parse(data) : null }));
		});
		req.on('error', reject);
		if (payload) req.write(payload);
		req.end();
	});
}

const rpc = (id, method, params) => ({ jsonrpc: '2.0', id, method, ...(params && { params }) });

function fakeControl() {
	const calls = [];
	const control = { calls, getState: () => ({ inCall: true, microphoneControlState: 'unmuted' }) };
	for (const id of Object.keys(shared.commands)) {
		if (id === 'getState' || id === 'getCalendar') continue;
		control[id] = (...args) => { calls.push([id, ...args]); return id !== 'declineCall'; };
	}
	return control;
}

describe('mcp option', () => {
	it('is off by default, on port 28615, and needs a restart', () => {
		assert.deepEqual(options.mcp.default, { enabled: false, port: 28615, toolsFile: '' });
		assert.equal(McpServer.DEFAULT_PORT, options.mcp.default.port);
		assert.equal(options.mcp.applyMode, 'restart');
	});
});

describe('MCP server', () => {
	let server;
	let port;
	const control = fakeControl();
	const graphCalls = [];
	const graph = {
		getCalendarView: async (...args) => { graphCalls.push(['getCalendarView', ...args]); return { success: true, data: { value: [{ subject: 'x' }] } }; },
		searchPeople: async () => ({ success: false, error: 'Forbidden', status: 403 }),
	};

	before(async () => {
		// Port 0 is refused by the option check, so find a free port first.
		port = await new Promise((resolve) => {
			const probe = http.createServer().listen(0, '127.0.0.1', () => {
				const { port: free } = probe.address();
				probe.close(() => resolve(free));
			});
		});
		server = new McpServer({
			getControl: () => control, getGraphApiClient: () => graph,
			config: { mcp: { port }, graphApi: { enabled: true } }, version: '9.9.9', logger: quietLogger,
		});
		assert.equal(await server.start(), true);
	});
	after(() => server.stop());

	it('negotiates the protocol version on initialize', async () => {
		const known = await request(port, { body: rpc(1, 'initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '1' } }) });
		assert.equal(known.status, 200);
		assert.equal(known.body.result.protocolVersion, '2025-06-18');
		assert.deepEqual(known.body.result.serverInfo, { name: 'teams-for-linux', title: 'Teams for Linux', version: '9.9.9' });
		assert.ok(known.body.result.capabilities.tools);
		assert.equal(known.headers['mcp-session-id'], undefined);

		const unknown = await request(port, { body: rpc(2, 'initialize', { protocolVersion: '1999-01-01', capabilities: {}, clientInfo: { name: 't', version: '1' } }) });
		assert.equal(unknown.body.result.protocolVersion, LATEST_PROTOCOL_VERSION);
	});

	it('acknowledges notifications with 202 and no body', async () => {
		const res = await request(port, { body: { jsonrpc: '2.0', method: 'notifications/initialized' } });
		assert.equal(res.status, 202);
		assert.equal(res.body, null);
	});

	it('lists every contract command except get-calendar, plus the Graph tools', async () => {
		const res = await request(port, { body: rpc(3, 'tools/list') });
		const names = res.body.result.tools.map((tool) => tool.name);
		for (const expected of ['toggle_mute', 'mute', 'unmute', 'toggle_video', 'toggle_hand_raise', 'leave_call',
			'accept_audio', 'accept_video', 'decline_call', 'set_status', 'reset_status', 'get_state',
			'get_calendar', 'create_calendar_event', 'update_calendar_event', 'delete_calendar_event',
			'get_profile', 'search_people', 'send_chat_message', 'list_mail']) {
			assert.ok(names.includes(expected), expected);
		}
		assert.equal(new Set(names).size, names.length);
		const setStatus = res.body.result.tools.find((tool) => tool.name === 'set_status');
		assert.deepEqual(setStatus.inputSchema.properties.status.enum, shared.presence.settable);
		assert.deepEqual(setStatus.inputSchema.required, ['status']);
	});

	it('dispatches control tools with their arguments in contract order', async () => {
		const res = await request(port, { body: rpc(4, 'tools/call', { name: 'set_status', arguments: { status: 'busy' } }) });
		assert.equal(res.body.result.isError, false);
		assert.deepEqual(res.body.result.structuredContent, { dispatched: true });
		assert.deepEqual(control.calls.at(-1), ['setStatus', 'busy']);

		await request(port, { body: rpc(5, 'tools/call', { name: 'mute', arguments: { force: true } }) });
		assert.deepEqual(control.calls.at(-1), ['mute', true]);

		const declined = await request(port, { body: rpc(6, 'tools/call', { name: 'decline_call', arguments: {} }) });
		assert.deepEqual(declined.body.result.structuredContent, { dispatched: false });
	});

	it('returns the state snapshot from get_state', async () => {
		const res = await request(port, { body: rpc(7, 'tools/call', { name: 'get_state' }) });
		assert.deepEqual(res.body.result.structuredContent, { inCall: true, microphoneControlState: 'unmuted' });
	});

	it('reports invalid arguments as a tool error without calling the tool', async () => {
		const before = control.calls.length;
		for (const args of [{ status: 'sleeping' }, {}, { status: 'busy', extra: 1 }, { status: 3 }]) {
			const res = await request(port, { body: rpc(8, 'tools/call', { name: 'set_status', arguments: args }) });
			assert.equal(res.body.result.isError, true);
			assert.match(res.body.result.content[0].text, /^Invalid arguments/);
		}
		assert.equal(control.calls.length, before);
	});

	it('validates the calendar range before asking Graph', async () => {
		const refused = await request(port, { body: rpc(9, 'tools/call', { name: 'get_calendar', arguments: { startDate: '2026-12-09', endDate: '2026-12-08' } }) });
		assert.equal(refused.body.result.isError, true);
		assert.equal(graphCalls.length, 0);

		const res = await request(port, { body: rpc(10, 'tools/call', { name: 'get_calendar', arguments: { startDate: '2026-12-08', endDate: '2026-12-09' } }) });
		assert.deepEqual(res.body.result.structuredContent, { value: [{ subject: 'x' }] });
		assert.deepEqual(graphCalls, [['getCalendarView', '2026-12-08', '2026-12-09']]);
	});

	it('turns a failed Graph request into a tool error', async () => {
		const res = await request(port, { body: rpc(11, 'tools/call', { name: 'search_people', arguments: { query: 'a' } }) });
		assert.equal(res.body.result.isError, true);
		assert.match(res.body.result.content[0].text, /HTTP 403/);
	});

	it('answers unknown tools and methods with JSON-RPC errors', async () => {
		const tool = await request(port, { body: rpc(12, 'tools/call', { name: 'nope' }) });
		assert.equal(tool.body.error.code, -32602);
		const method = await request(port, { body: rpc(13, 'resources/list') });
		assert.equal(method.body.error.code, -32601);
		assert.equal(method.body.id, 13);
	});

	it('refuses foreign origins and hosts (DNS rebinding)', async () => {
		const origin = await request(port, { body: rpc(14, 'ping'), headers: { Origin: 'https://evil.example' } });
		assert.equal(origin.status, 403);
		const host = await request(port, { body: rpc(15, 'ping'), headers: { Host: `evil.example:${port}` } });
		assert.equal(host.status, 403);
		const local = await request(port, { body: rpc(16, 'ping'), headers: { Origin: `http://localhost:${port}`, Host: `localhost:${port}` } });
		assert.equal(local.status, 200);
	});

	it('rejects other methods, paths, versions and malformed bodies', async () => {
		const get = await request(port, { method: 'GET' });
		assert.equal(get.status, 405);
		assert.equal(get.headers.allow, 'POST');
		assert.equal((await request(port, { body: rpc(17, 'ping'), headers: { path: '/other' } })).status, 404);
		assert.equal((await request(port, { body: rpc(18, 'ping'), headers: { 'MCP-Protocol-Version': '1999-01-01' } })).status, 400);
		assert.equal((await request(port, { body: rpc(19, 'ping'), headers: { 'Content-Type': 'text/plain' } })).status, 415);
		const parse = await request(port, { body: '{not json' });
		assert.equal(parse.status, 400);
		assert.equal(parse.body.error.code, -32700);
		const incomplete = await request(port, { body: rpc(20, 'initialize', { protocolVersion: '2025-11-25' }) });
		assert.ok(incomplete.body.error, 'initialize without capabilities and clientInfo is refused');
		assert.equal((await request(port, { body: 'x'.repeat(1024 * 1024 + 1) })).status, 413);
	});
});

describe('MCP server startup', () => {
	it('leaves out the Graph tools when the Graph API is off', async () => {
		const server = new McpServer({ getControl: () => null, getGraphApiClient: () => null, config: { mcp: { port: 1 } }, logger: quietLogger });
		const warnings = [];
		const bad = new McpServer({ config: { mcp: { port: 70000 } }, logger: { ...quietLogger, warn: (m) => warnings.push(m) } });
		assert.equal(await bad.start(), false);
		assert.match(warnings[0], /mcp\.port/);
		assert.equal(server.port, 1);
	});

	it('reports a port that is already in use instead of throwing', async () => {
		const blocker = http.createServer();
		await new Promise((resolve) => blocker.listen(0, '127.0.0.1', resolve));
		const { port } = blocker.address();
		const warnings = [];
		const server = new McpServer({ config: { mcp: { port } }, logger: { ...quietLogger, warn: (m) => warnings.push(m) } });
		assert.equal(await server.start(), false);
		assert.match(warnings[0], /already in use/);
		await new Promise((resolve) => blocker.close(resolve));
	});
});

describe('MCP server with a tools file', () => {
	const fs = require('node:fs');
	const os = require('node:os');
	const path = require('node:path');

	it('lists file-defined tools, reloads on change, and reports them in mcp_tools_status', async () => {
		const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'mcp-server-'));
		const file = path.join(dir, 'mcp-tools.json');
		const writeTools = (tools, offset) => {
			fs.writeFileSync(file, JSON.stringify({ tools }));
			const stamp = new Date(Date.now() + offset);
			fs.utimesSync(file, stamp, stamp);
		};
		writeTools([{ name: 'get_planner_tasks', description: 'Planner', request: { path: '/me/planner/tasks' } }], 1000);

		const requests = [];
		const graph = { makeRequest: async (...args) => { requests.push(args); return { success: true, data: { value: ['task'] } }; } };
		const port = await new Promise((resolve) => {
			const probe = http.createServer().listen(0, '127.0.0.1', () => {
				const { port: free } = probe.address();
				probe.close(() => resolve(free));
			});
		});
		const server = new McpServer({
			getControl: () => null, getGraphApiClient: () => graph, getCaptureWebContents: () => null, userDataPath: dir,
			config: { mcp: { port }, graphApi: { enabled: true } }, logger: quietLogger,
		});
		await server.start();
		try {
			const names = async () => (await request(port, { body: rpc(1, 'tools/list') })).body.result.tools.map((tool) => tool.name);
			assert.ok((await names()).includes('get_planner_tasks'));
			assert.ok((await names()).includes('graph_get'));
			assert.ok((await names()).includes('network_capture_start'));

			const called = await request(port, { body: rpc(2, 'tools/call', { name: 'get_planner_tasks', arguments: {} }) });
			assert.deepEqual(called.body.result.structuredContent, { value: ['task'] });
			assert.equal(requests[0][0], '/me/planner/tasks');

			writeTools([{ name: 'renamed', description: 'x', request: { path: '/me' } }, { name: 'broken', description: 'x', request: { path: '/u/{id}' } }], 5000);
			const after = await names();
			assert.ok(after.includes('renamed') && !after.includes('get_planner_tasks'));

			const status = await request(port, { body: rpc(3, 'tools/call', { name: 'mcp_tools_status', arguments: {} }) });
			const report = status.body.result.structuredContent;
			assert.equal(report.file, file);
			assert.deepEqual(report.loaded, ['renamed']);
			assert.equal(report.errors[0].name, 'broken');
		} finally {
			server.stop();
		}
	});
});
