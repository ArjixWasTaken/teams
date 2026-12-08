'use strict';

const PROTOCOL_VERSION = '1.3';
const MAX_BODY_CHARS = 64 * 1024;
const MAX_POST_DATA = 64 * 1024;

const DEFAULT_HOSTS = ['*.microsoft.com', '*.office.com', '*.office.net', '*.skype.com', '*.live.com', '*.cloud.microsoft', '*.microsoftonline.com'];

// Sign-in hosts: their request and response bodies carry credentials and tokens.
const LOGIN_HOSTS = ['login.microsoftonline.com', 'login.live.com', 'login.windows.net', 'login.microsoft.com'];

const SECRET_HEADER = /^(authorization|cookie|set-cookie|proxy-authorization)$|token|auth/i;
const SECRET_QUERY = /^(access_token|id_token|refresh_token|token|skypetoken|code|sig|signature|client_secret)$/i;
const TEXT_MIME = /json|text|xml|javascript|x-www-form-urlencoded/i;

function hostMatches(host, patterns) {
	return patterns.some((pattern) => {
		if (pattern === '*') return true;
		if (pattern.startsWith('*.')) {
			const domain = pattern.slice(2);
			return host === domain || host.endsWith(`.${domain}`);
		}
		return host === pattern;
	});
}

const isLoginHost = (host) => hostMatches(host, LOGIN_HOSTS) || host.endsWith('.login.microsoftonline.com');

function redactHeaders(headers = {}) {
	const out = {};
	for (const [name, value] of Object.entries(headers)) out[name] = SECRET_HEADER.test(name) ? '[redacted]' : value;
	return out;
}

function redactUrl(raw) {
	try {
		const url = new URL(raw);
		for (const key of [...url.searchParams.keys()]) {
			if (SECRET_QUERY.test(key)) url.searchParams.set(key, '[redacted]');
		}
		return url;
	} catch {
		return null;
	}
}

const truncate = (text, max) => (text.length > max ? `${text.slice(0, max)}…[truncated ${text.length - max} chars]` : text);

/**
 * Records the HTTP requests a Teams page makes, through the Chrome DevTools
 * Protocol on its webContents. Out-of-process iframes and workers (the apps
 * Teams embeds, such as Planner) are auto-attached and recorded too.
 *
 * Kept in memory only. Credential headers, token-like query parameters and
 * everything sent to or from the sign-in hosts are never stored.
 */
class NetworkCapture {
	#getWebContents;
	#logger;
	#maxEntries;
	#entries = [];
	#byKey = new Map();
	#targets = new Map();
	#sequence = 0;
	#session = null;

	constructor({ getWebContents, logger = console, maxEntries = 1000 } = {}) {
		this.#getWebContents = getWebContents;
		this.#logger = logger;
		this.#maxEntries = maxEntries;
	}

	get active() {
		return this.#session !== null;
	}

	status() {
		const session = this.#session;
		return {
			active: session !== null,
			recorded: this.#entries.length,
			...(session && {
				hosts: session.hosts, includeBodies: session.includeBodies,
				stopsAt: new Date(session.stopsAt).toISOString(), attachedTargets: this.#targets.size,
			}),
		};
	}

	/**
	 * @returns {Promise<{ ok: true } | { ok: false, error: string }>}
	 */
	async start({ hosts = DEFAULT_HOSTS, includeBodies = false, minutes = 15 } = {}) {
		this.stop();
		const webContents = this.#getWebContents?.();
		if (!webContents || webContents.isDestroyed?.()) return { ok: false, error: 'The Teams window is not available.' };
		const debuggerApi = webContents.debugger;
		if (debuggerApi.isAttached()) {
			return { ok: false, error: 'Another debugger is attached to the Teams page. Close DevTools and try again.' };
		}
		try {
			debuggerApi.attach(PROTOCOL_VERSION);
		} catch (error) {
			return { ok: false, error: `Could not attach to the Teams page: ${error.message}` };
		}

		this.#entries = [];
		this.#byKey.clear();
		this.#targets.clear();
		const session = {
			debuggerApi, hosts, includeBodies,
			stopsAt: Date.now() + minutes * 60_000,
			onMessage: (_event, method, params, sessionId) => this.#onMessage(session, method, params, sessionId),
			onDetach: () => {
				if (this.#session === session) this.#end('detached');
			},
			timer: setTimeout(() => {
				if (this.#session === session) this.stop();
			}, minutes * 60_000),
		};
		session.timer.unref?.();
		this.#session = session;
		debuggerApi.on('message', session.onMessage);
		debuggerApi.on('detach', session.onDetach);

		try {
			await this.#enable(session, undefined);
		} catch (error) {
			this.stop();
			return { ok: false, error: `Could not enable network capture: ${error.message}` };
		}
		this.#logger.info('[MCP] Network capture started');
		return { ok: true };
	}

	stop() {
		const session = this.#session;
		if (!session) return;
		this.#end('stopped');
		try {
			if (session.debuggerApi.isAttached()) session.debuggerApi.detach();
		} catch {
			// The page may already be gone.
		}
	}

	#end(reason) {
		const session = this.#session;
		this.#session = null;
		clearTimeout(session.timer);
		session.debuggerApi.removeListener('message', session.onMessage);
		session.debuggerApi.removeListener('detach', session.onDetach);
		this.#logger.info('[MCP] Network capture ended', { reason, recorded: this.#entries.length });
	}

	async #enable(session, sessionId) {
		const send = (method, params) => session.debuggerApi.sendCommand(method, params, sessionId);
		await send('Network.enable', { maxPostDataSize: MAX_POST_DATA });
		await send('Target.setAutoAttach', { autoAttach: true, waitForDebuggerOnStart: false, flatten: true });
	}

	#onMessage(session, method, params, sessionId) {
		if (this.#session !== session || !params) return;
		const key = (requestId) => `${sessionId ?? ''}:${requestId}`;
		switch (method) {
			case 'Target.attachedToTarget': {
				const { sessionId: child, targetInfo } = params;
				this.#targets.set(child, { type: targetInfo?.type, url: targetInfo?.url });
				this.#enable(session, child).catch(() => {});
				break;
			}
			case 'Target.detachedFromTarget':
				this.#targets.delete(params.sessionId);
				break;
			case 'Network.requestWillBeSent':
				this.#onRequest(session, key(params.requestId), params, sessionId);
				break;
			case 'Network.responseReceived': {
				const entry = this.#byKey.get(key(params.requestId));
				if (!entry) break;
				entry.status = params.response?.status ?? null;
				entry.mimeType = params.response?.mimeType ?? null;
				entry.responseHeaders = redactHeaders(params.response?.headers);
				break;
			}
			case 'Network.loadingFinished': {
				const entry = this.#byKey.get(key(params.requestId));
				if (!entry) break;
				entry.size = params.encodedDataLength ?? null;
				entry.done = true;
				if (session.includeBodies && !isLoginHost(entry.host) && TEXT_MIME.test(entry.mimeType ?? '')) {
					session.debuggerApi.sendCommand('Network.getResponseBody', { requestId: params.requestId }, sessionId)
						.then(({ body, base64Encoded }) => {
							const text = base64Encoded ? Buffer.from(body, 'base64').toString('utf8') : body;
							entry.responseBody = truncate(text, MAX_BODY_CHARS);
						})
						.catch(() => {});
				}
				break;
			}
			case 'Network.loadingFailed': {
				const entry = this.#byKey.get(key(params.requestId));
				if (entry) {
					entry.error = params.errorText ?? 'failed';
					entry.done = true;
				}
				break;
			}
			default:
				break;
		}
	}

	#onRequest(session, key, params, sessionId) {
		const request = params.request ?? {};
		const url = redactUrl(request.url ?? '');
		if (!url || !/^https?:$/.test(url.protocol) || !hostMatches(url.host, session.hosts)) return;

		const previous = this.#byKey.get(key);
		if (previous && params.redirectResponse) {
			previous.status = params.redirectResponse.status;
			previous.redirectedTo = url.href;
			previous.done = true;
		}

		const login = isLoginHost(url.host);
		const target = sessionId ? this.#targets.get(sessionId) : { type: 'page' };
		const entry = {
			id: ++this.#sequence,
			time: new Date((params.wallTime ?? Date.now() / 1000) * 1000).toISOString(),
			method: request.method,
			url: url.href,
			host: url.host,
			path: url.pathname,
			type: params.type ?? null,
			target: target ? { type: target.type, ...(target.url && { url: redactUrl(target.url)?.href ?? null }) } : null,
			requestHeaders: redactHeaders(request.headers),
			...(request.hasPostData && { postData: login ? '[not recorded for sign-in hosts]' : truncate(request.postData ?? '', MAX_POST_DATA) }),
			status: null,
			mimeType: null,
			done: false,
		};
		this.#byKey.set(key, entry);
		this.#entries.push(entry);
		while (this.#entries.length > this.#maxEntries) {
			const dropped = this.#entries.shift();
			for (const [entryKey, value] of this.#byKey) {
				if (value === dropped) this.#byKey.delete(entryKey);
			}
		}
	}

	/** A compact listing, oldest first, of the last `limit` matching requests. */
	list({ filter, method, limit = 100 } = {}) {
		const needle = filter?.toLowerCase();
		const matching = this.#entries.filter((entry) =>
			(!needle || entry.url.toLowerCase().includes(needle))
			&& (!method || entry.method === method.toUpperCase()));
		return {
			...this.status(),
			matching: matching.length,
			requests: matching.slice(-limit).map(({ id, time, method: verb, host, url, status, type, size, target, error }) => {
				const { pathname, search } = new URL(url);
				return {
					id, time, method: verb, host, path: truncate(pathname + search, 300), status, type,
					...(size !== undefined && { size }), ...(target?.type && target.type !== 'page' && { target: target.type }),
					...(error && { error }),
				};
			}),
		};
	}

	get(id) {
		return this.#entries.find((entry) => entry.id === id) ?? null;
	}
}

NetworkCapture.DEFAULT_HOSTS = DEFAULT_HOSTS;

module.exports = { NetworkCapture, hostMatches, redactHeaders, redactUrl };
