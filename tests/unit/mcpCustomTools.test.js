'use strict';

const { describe, it, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const { CustomToolsFile, buildCustomTools, renderUrl, renderBody } = require('../../app/mcp/customTools');
const { fromGraph, fail } = require('../../app/mcp/tools');
const GraphApiClient = require('../../app/graphApi');
const { resolveRequestUrl } = require('../../app/graphApi');

const planner = {
	name: 'get_planner_tasks',
	description: 'Planner tasks assigned to me',
	inputSchema: { type: 'object', properties: { top: { type: 'integer' } } },
	request: { method: 'GET', path: '/me/planner/tasks', query: { $top: '{top}' } },
	paginate: true,
};

function tempFile() {
	const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'mcp-tools-'));
	return path.join(dir, 'mcp-tools.json');
}

function write(file, value) {
	fs.writeFileSync(file, typeof value === 'string' ? value : JSON.stringify(value));
	// Make sure the modification stamp changes even within one clock tick.
	const later = new Date(Date.now() + Math.floor(Math.random() * 100_000) + 1000);
	fs.utimesSync(file, later, later);
}

function build(state, graph, builtinNames = new Set(['get_state'])) {
	return buildCustomTools(state, { builtinNames, getGraphApiClient: () => graph, fromGraph, fail });
}

describe('templating', () => {
	it('encodes path arguments and drops absent query placeholders', () => {
		const request = { path: '/planner/plans/{planId}/tasks', query: { $top: '{top}', $select: 'id,title', $filter: "title eq '{title}'" } };
		assert.equal(renderUrl(request, { planId: 'a/b c' }), "/planner/plans/a%2Fb%20c/tasks?%24select=id%2Ctitle&%24filter=title+eq+%27%27");
		assert.equal(renderUrl(request, { planId: 'x', top: 5, title: 'Q4' }), "/planner/plans/x/tasks?%24top=5&%24select=id%2Ctitle&%24filter=title+eq+%27Q4%27");
	});

	it('treats doubled braces as literal braces', () => {
		assert.equal(renderUrl({ path: '/x/{{literal}}' }, {}), '/x/{literal}');
	});

	it('substitutes typed values in the body and omits absent ones', () => {
		const body = { title: '{title}', percentComplete: '{done}', note: 'by {who}', list: ['{title}', '{missing}'] };
		assert.deepEqual(renderBody(body, { title: 'T', done: 100, who: 'me' }), { title: 'T', percentComplete: 100, note: 'by me', list: ['T'] });
	});
});

describe('tools file', () => {
	let file;
	beforeEach(() => { file = tempFile(); });

	it('reports a missing file as empty', () => {
		const state = new CustomToolsFile(file).read();
		assert.equal(state.missing, true);
		assert.deepEqual(state.definitions, []);
	});

	it('loads valid entries and reports the others with a reason', () => {
		write(file, { tools: [
			planner,
			{ name: 'bad name!', description: 'x', request: { path: '/me' } },
			{ name: 'undeclared', description: 'x', request: { path: '/users/{id}' } },
			{ name: 'auth', description: 'x', request: { path: '/me', headers: { Authorization: 'x' } } },
			{ name: 'paged_post', description: 'x', paginate: true, request: { method: 'POST', path: '/me' } },
			{ ...planner },
			{ name: 'get_state', description: 'clash', request: { path: '/me' } },
		] });
		const state = new CustomToolsFile(file).read();
		const { tools, errors } = build(state, null);
		assert.deepEqual([...tools.keys()], ['get_planner_tasks']);
		const reasons = Object.fromEntries(errors.map((error) => [error.name ?? error.index, error.error]));
		assert.match(reasons['bad name!'], /pattern/);
		assert.match(reasons.undeclared, /not declared.*id/);
		assert.match(reasons.auth, /may not be set/);
		assert.match(reasons.paged_post, /paginate/);
		assert.match(reasons.get_planner_tasks, /duplicate/);
		assert.match(reasons.get_state, /built-in/);
	});

	it('reports invalid JSON without throwing', () => {
		write(file, '{ nope');
		assert.match(new CustomToolsFile(file).read().errors[0].error, /not valid JSON/);
	});

	it('re-reads the file only when it changes', () => {
		write(file, { tools: [planner] });
		const tools = new CustomToolsFile(file);
		const first = tools.read();
		assert.equal(tools.read(), first, 'unchanged file is not parsed again');
		write(file, { tools: [] });
		assert.deepEqual(tools.read().definitions, []);
	});
});

describe('running a custom tool', () => {
	it('sends the rendered request with the definition\'s resource, paginating when asked', async () => {
		const calls = [];
		const graph = {
			_collectAllPages: async (...args) => { calls.push(['pages', ...args]); return { success: true, data: { value: [1] } }; },
			makeRequest: async (...args) => { calls.push(['request', ...args]); return { success: true, data: null, status: 204 }; },
		};
		const file = tempFile();
		write(file, { tools: [planner, {
			name: 'complete_task', description: 'x', resource: 'https://graph.microsoft.com',
			inputSchema: { type: 'object', properties: { id: { type: 'string' }, etag: { type: 'string' } } },
			request: { method: 'PATCH', path: '/planner/tasks/{id}', headers: { 'If-Match': '{etag}' }, body: { percentComplete: 100 } },
		}] });
		const { tools } = build(new CustomToolsFile(file).read(), graph);

		const listed = await tools.get('get_planner_tasks').run({ top: 3 });
		assert.deepEqual(listed.structuredContent, { value: [1] });
		assert.deepEqual(calls[0], ['pages', '/me/planner/tasks?%24top=3', { method: 'GET', resource: 'https://graph.microsoft.com', headers: {} }]);
		assert.equal(tools.get('get_planner_tasks').definition.annotations.readOnlyHint, true);

		const patched = await tools.get('complete_task').run({ id: 'T1', etag: 'W/"1"' });
		assert.equal(patched.isError, false);
		assert.deepEqual(patched.structuredContent, { result: null });
		assert.deepEqual(calls[1], ['request', '/planner/tasks/T1', {
			method: 'PATCH', resource: 'https://graph.microsoft.com', headers: { 'If-Match': 'W/"1"' }, body: { percentComplete: 100 },
		}]);
		assert.equal(tools.get('complete_task').definition.annotations.readOnlyHint, false);
	});
});

describe('Graph client request URLs', () => {
	it('keeps requests on the token resource\'s host', () => {
		assert.equal(resolveRequestUrl('/me', 'https://graph.microsoft.com'), 'https://graph.microsoft.com/v1.0/me');
		assert.equal(resolveRequestUrl('https://graph.microsoft.com/beta/me', 'https://graph.microsoft.com'), 'https://graph.microsoft.com/beta/me');
		assert.equal(resolveRequestUrl('/api/x', 'https://tasks.office.com'), 'https://tasks.office.com/api/x');
		assert.equal(resolveRequestUrl('https://evil.example/me', 'https://graph.microsoft.com'), null);
		assert.equal(resolveRequestUrl('http://graph.microsoft.com/v1.0/me', 'https://graph.microsoft.com'), null);
		assert.equal(resolveRequestUrl('/me', 'http://graph.microsoft.com'), null);
	});

	it('refuses a foreign host before fetching a token, and caches tokens per resource', async () => {
		const client = new GraphApiClient({ graphApi: { enabled: true } });
		const resources = [];
		client.mainWindow = { webContents: { executeJavaScript: async (script) => {
			resources.push(/acquireToken\(("[^"]+")/.exec(script)[1]);
			return { success: true, token: 't', expiry: new Date(Date.now() + 3_600_000).toISOString() };
		} } };
		const refused = await client.makeRequest('https://evil.example/me');
		assert.equal(refused.success, false);
		assert.deepEqual(resources, []);

		await client.acquireToken(false, 'https://graph.microsoft.com');
		await client.acquireToken(false, 'https://graph.microsoft.com');
		await client.acquireToken(false, 'https://tasks.office.com');
		assert.deepEqual(resources, ['"https://graph.microsoft.com"', '"https://tasks.office.com"']);
	});
});
