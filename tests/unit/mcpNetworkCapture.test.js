'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert/strict');
const { EventEmitter } = require('node:events');

const { NetworkCapture, hostMatches, redactHeaders, redactUrl } = require('../../app/mcp/networkCapture');

const quietLogger = { info() {}, warn() {}, debug() {} };

class FakeDebugger extends EventEmitter {
	attached = false;
	commands = [];
	bodies = new Map();
	isAttached() { return this.attached; }
	attach() { this.attached = true; }
	detach() { this.attached = false; this.emit('detach', {}, 'target closed'); }
	async sendCommand(method, params, sessionId) {
		this.commands.push([method, params, sessionId]);
		if (method === 'Network.getResponseBody') return this.bodies.get(params.requestId) ?? { body: '', base64Encoded: false };
		return {};
	}
	event(method, params, sessionId) { this.emit('message', {}, method, params, sessionId); }
}

function setup(options) {
	const debuggerApi = new FakeDebugger();
	const webContents = { debugger: debuggerApi, isDestroyed: () => false };
	const capture = new NetworkCapture({ getWebContents: () => webContents, logger: quietLogger, ...options });
	return { capture, debuggerApi };
}

function request(debuggerApi, requestId, url, extra = {}, sessionId) {
	debuggerApi.event('Network.requestWillBeSent', {
		requestId, type: 'Fetch', wallTime: 1_700_000_000,
		request: { url, method: 'GET', headers: { Authorization: 'Bearer secret', Accept: 'application/json' }, ...extra },
	}, sessionId);
}

const flush = () => new Promise((resolve) => setImmediate(resolve));

describe('network capture', () => {
	it('enables the network domain and auto-attaches to embedded targets', async () => {
		const { capture, debuggerApi } = setup();
		assert.deepEqual(await capture.start(), { ok: true });
		assert.deepEqual(debuggerApi.commands.map(([method, , session]) => [method, session]), [
			['Network.enable', undefined], ['Target.setAutoAttach', undefined],
		]);
		debuggerApi.event('Target.attachedToTarget', { sessionId: 'S1', targetInfo: { type: 'iframe', url: 'https://tasks.office.com/app' } });
		await flush();
		assert.deepEqual(debuggerApi.commands.slice(2).map(([method, , session]) => [method, session]), [
			['Network.enable', 'S1'], ['Target.setAutoAttach', 'S1'],
		]);

		request(debuggerApi, 'r1', 'https://tasks.office.com/api/v1/tasks', {}, 'S1');
		const [entry] = capture.list().requests;
		assert.equal(entry.target, 'iframe');
		assert.equal(capture.get(entry.id).target.url, 'https://tasks.office.com/app');
	});

	it('records requests on matching hosts with credentials redacted', async () => {
		const { capture, debuggerApi } = setup();
		await capture.start({ hosts: ['graph.microsoft.com'], includeBodies: true });
		request(debuggerApi, 'r1', 'https://graph.microsoft.com/v1.0/me?access_token=abc&$top=1', { method: 'POST', hasPostData: true, postData: '{"a":1}' });
		request(debuggerApi, 'r2', 'https://example.com/other');
		debuggerApi.event('Network.responseReceived', { requestId: 'r1', response: { status: 200, mimeType: 'application/json', headers: { 'Set-Cookie': 'x', 'Content-Type': 'application/json' } } });
		debuggerApi.bodies.set('r1', { body: Buffer.from('{"ok":true}').toString('base64'), base64Encoded: true });
		debuggerApi.event('Network.loadingFinished', { requestId: 'r1', encodedDataLength: 42 });
		await flush();

		const list = capture.list();
		assert.equal(list.matching, 1);
		const entry = capture.get(list.requests[0].id);
		assert.equal(entry.status, 200);
		assert.equal(entry.size, 42);
		assert.equal(entry.requestHeaders.Authorization, '[redacted]');
		assert.equal(entry.requestHeaders.Accept, 'application/json');
		assert.equal(entry.responseHeaders['Set-Cookie'], '[redacted]');
		assert.match(entry.url, /access_token=%5Bredacted%5D/);
		assert.match(entry.url, /%24top=1|\$top=1/);
		assert.equal(entry.postData, '{"a":1}');
		assert.equal(entry.responseBody, '{"ok":true}');
	});

	it('never records sign-in bodies', async () => {
		const { capture, debuggerApi } = setup();
		await capture.start({ hosts: ['*'], includeBodies: true });
		request(debuggerApi, 'r1', 'https://login.microsoftonline.com/common/oauth2/v2.0/token', { method: 'POST', hasPostData: true, postData: 'refresh_token=x' });
		debuggerApi.event('Network.responseReceived', { requestId: 'r1', response: { status: 200, mimeType: 'application/json', headers: {} } });
		debuggerApi.event('Network.loadingFinished', { requestId: 'r1', encodedDataLength: 1 });
		await flush();
		const entry = capture.get(1);
		assert.equal(entry.postData, '[not recorded for sign-in hosts]');
		assert.equal(entry.responseBody, undefined);
		assert.ok(!debuggerApi.commands.some(([method]) => method === 'Network.getResponseBody'));
	});

	it('keeps a bounded ring buffer and filters the listing', async () => {
		const { capture, debuggerApi } = setup({ maxEntries: 3 });
		await capture.start({ hosts: ['*.microsoft.com'] });
		for (let i = 1; i <= 5; i++) request(debuggerApi, `r${i}`, `https://graph.microsoft.com/v1.0/item${i}`);
		const all = capture.list();
		assert.deepEqual(all.requests.map((entry) => entry.path), ['/v1.0/item3', '/v1.0/item4', '/v1.0/item5']);
		assert.deepEqual(capture.list({ filter: 'ITEM4' }).requests.map((entry) => entry.id), [4]);
		assert.equal(capture.list({ method: 'post' }).matching, 0);
		assert.equal(capture.list({ limit: 1 }).requests[0].id, 5);
	});

	it('stops, detaches and keeps what it recorded', async () => {
		const { capture, debuggerApi } = setup();
		await capture.start();
		request(debuggerApi, 'r1', 'https://graph.microsoft.com/v1.0/me');
		capture.stop();
		assert.equal(debuggerApi.attached, false);
		assert.equal(capture.active, false);
		request(debuggerApi, 'r2', 'https://graph.microsoft.com/v1.0/me');
		assert.equal(capture.list().matching, 1);
	});

	it('refuses when another debugger is attached', async () => {
		const { capture, debuggerApi } = setup();
		debuggerApi.attached = true;
		const result = await capture.start();
		assert.equal(result.ok, false);
		assert.match(result.error, /DevTools/);
	});

	it('ends when the page detaches the debugger', async () => {
		const { capture, debuggerApi } = setup();
		await capture.start();
		debuggerApi.emit('detach', {}, 'target closed');
		assert.equal(capture.active, false);
	});
});

describe('capture helpers', () => {
	it('matches hosts', () => {
		assert.ok(hostMatches('graph.microsoft.com', ['*.microsoft.com']));
		assert.ok(hostMatches('microsoft.com', ['*.microsoft.com']));
		assert.ok(!hostMatches('evilmicrosoft.com', ['*.microsoft.com']));
		assert.ok(hostMatches('anything.example', ['*']));
	});

	it('redacts credential headers and token query parameters', () => {
		assert.deepEqual(redactHeaders({ authorization: 'a', 'X-Skypetoken': 'b', 'x-ms-client-request-id': 'c' }),
			{ authorization: '[redacted]', 'X-Skypetoken': '[redacted]', 'x-ms-client-request-id': 'c' });
		assert.equal(redactUrl('https://a.example/?sig=1&x=2').searchParams.get('sig'), '[redacted]');
	});
});
