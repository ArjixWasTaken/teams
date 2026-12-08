'use strict';

const fs = require('node:fs');
const { AjvJsonSchemaValidator } = require('@modelcontextprotocol/sdk/validation/ajv');
const { GRAPH_RESOURCE } = require('../graphApi');

const NAME_PATTERN = '^[A-Za-z0-9_-]{1,64}$';
const PLACEHOLDER = /\{\{|\}\}|\{([A-Za-z_][A-Za-z0-9_]*)\}/g;
const FORBIDDEN_HEADERS = new Set(['authorization', 'cookie', 'host']);

// What one entry of the tools file must look like.
const DEFINITION_SCHEMA = {
	type: 'object',
	required: ['name', 'description', 'request'],
	additionalProperties: false,
	properties: {
		name: { type: 'string', pattern: NAME_PATTERN },
		title: { type: 'string' },
		description: { type: 'string', minLength: 1 },
		inputSchema: { type: 'object' },
		resource: { type: 'string', pattern: '^https://' },
		paginate: { type: 'boolean' },
		annotations: { type: 'object' },
		request: {
			type: 'object',
			required: ['path'],
			additionalProperties: false,
			properties: {
				method: { enum: ['GET', 'POST', 'PATCH', 'PUT', 'DELETE'] },
				path: { type: 'string', minLength: 1 },
				query: { type: 'object', additionalProperties: { type: ['string', 'number', 'boolean'] } },
				headers: { type: 'object', additionalProperties: { type: 'string' } },
				body: {},
			},
		},
	},
};

const EMPTY_INPUT = { type: 'object', properties: {}, additionalProperties: false };

/** The argument names a template string uses. `{{` and `}}` are literal braces. */
function placeholders(text) {
	const names = [];
	for (const match of String(text).matchAll(PLACEHOLDER)) if (match[1]) names.push(match[1]);
	return names;
}

function interpolate(text, args, encode) {
	return String(text).replaceAll(PLACEHOLDER, (token, name) => {
		if (!name) return token[0];
		const value = args[name];
		if (value === undefined) return '';
		const textValue = typeof value === 'string' ? value : JSON.stringify(value);
		return encode ? encodeURIComponent(textValue) : textValue;
	});
}

const exactPlaceholder = (text) => {
	const match = /^\{([A-Za-z_][A-Za-z0-9_]*)\}$/.exec(text);
	return match ? match[1] : null;
};

function collectBodyPlaceholders(node, names) {
	if (typeof node === 'string') names.push(...placeholders(node));
	else if (Array.isArray(node)) for (const item of node) collectBodyPlaceholders(item, names);
	else if (node && typeof node === 'object') for (const value of Object.values(node)) collectBodyPlaceholders(value, names);
	return names;
}

// A string that is exactly "{arg}" becomes the typed argument, and its key or
// array slot is left out when the argument is absent.
const OMIT = Symbol('omit');
function renderBody(node, args) {
	if (typeof node === 'string') {
		const name = exactPlaceholder(node);
		if (name) return args[name] === undefined ? OMIT : args[name];
		return interpolate(node, args, false);
	}
	if (Array.isArray(node)) return node.map((item) => renderBody(item, args)).filter((item) => item !== OMIT);
	if (node && typeof node === 'object') {
		const out = {};
		for (const [key, value] of Object.entries(node)) {
			const rendered = renderBody(value, args);
			if (rendered !== OMIT) out[key] = rendered;
		}
		return out;
	}
	return node;
}

/** The URL path plus query string for one call of a definition. */
function renderUrl(request, args) {
	let url = interpolate(request.path, args, true);
	const params = new URLSearchParams();
	for (const [key, value] of Object.entries(request.query ?? {})) {
		const name = typeof value === 'string' ? exactPlaceholder(value) : null;
		if (name && args[name] === undefined) continue;
		params.append(key, typeof value === 'string' ? interpolate(value, args, false) : String(value));
	}
	const query = params.toString();
	if (query) url += (url.includes('?') ? '&' : '?') + query;
	return url;
}

/**
 * Checks one definition beyond its schema. Returns an error message or null.
 */
function checkDefinition(definition, compileInput) {
	const input = definition.inputSchema ?? EMPTY_INPUT;
	if (input.type !== 'object') return 'inputSchema must have "type": "object"';
	try {
		compileInput(input);
	} catch (error) {
		return `inputSchema does not compile: ${error.message}`;
	}
	const declared = new Set(Object.keys(input.properties ?? {}));
	const { request } = definition;
	const used = [
		...placeholders(request.path),
		...Object.values(request.query ?? {}).flatMap((value) => placeholders(value)),
		...Object.values(request.headers ?? {}).flatMap((value) => placeholders(value)),
		...collectBodyPlaceholders(request.body, []),
	];
	const unknown = used.filter((name) => !declared.has(name));
	if (unknown.length) return `placeholders not declared in inputSchema.properties: ${[...new Set(unknown)].join(', ')}`;
	const forbidden = Object.keys(request.headers ?? {}).filter((name) => FORBIDDEN_HEADERS.has(name.toLowerCase()));
	if (forbidden.length) return `headers that may not be set: ${forbidden.join(', ')}`;
	if (definition.paginate && (request.method ?? 'GET') !== 'GET') return 'paginate is only for GET requests';
	return null;
}

/**
 * The tools file: MCP tools defined as Microsoft API request templates,
 * re-read whenever it changes on disk.
 */
class CustomToolsFile {
	#path;
	#validator = new AjvJsonSchemaValidator();
	#checkEntry = this.#validator.getValidator(DEFINITION_SCHEMA);
	#stamp = null;
	#state = { definitions: [], errors: [] };

	constructor(path) {
		this.#path = path;
	}

	get path() {
		return this.#path;
	}

	/**
	 * The valid definitions and the errors of the rest, re-parsed only when the
	 * file's modification time or size has changed.
	 */
	read() {
		let stat;
		try {
			stat = fs.statSync(this.#path);
		} catch {
			this.#stamp = null;
			this.#state = { definitions: [], errors: [], missing: true };
			return this.#state;
		}
		const stamp = `${stat.mtimeMs}:${stat.size}`;
		if (stamp === this.#stamp) return this.#state;
		this.#stamp = stamp;
		this.#state = this.#parse(fs.readFileSync(this.#path, 'utf8'));
		return this.#state;
	}

	#parse(text) {
		let document;
		try {
			document = JSON.parse(text);
		} catch (error) {
			return { definitions: [], errors: [{ error: `The file is not valid JSON: ${error.message}` }] };
		}
		const entries = Array.isArray(document) ? document : document?.tools;
		if (!Array.isArray(entries)) return { definitions: [], errors: [{ error: 'Expected an object with a "tools" array' }] };

		const definitions = [];
		const errors = [];
		const seen = new Set();
		const compileInput = (schema) => this.#validator.getValidator(schema);
		entries.forEach((entry, index) => {
			const label = { index, ...(typeof entry?.name === 'string' && { name: entry.name }) };
			const { valid, errorMessage } = this.#checkEntry(entry);
			if (!valid) return errors.push({ ...label, error: errorMessage });
			const problem = checkDefinition(entry, compileInput);
			if (problem) return errors.push({ ...label, error: problem });
			if (seen.has(entry.name)) return errors.push({ ...label, error: 'duplicate name' });
			seen.add(entry.name);
			definitions.push(entry);
		});
		return { definitions, errors };
	}
}

/**
 * Turns valid definitions into tools, skipping names a built-in tool has.
 *
 * @returns {{ tools: Map<string, object>, errors: object[] }}
 */
function buildCustomTools(state, { builtinNames, getGraphApiClient, fromGraph, fail }) {
	const tools = new Map();
	const errors = [...state.errors];
	for (const definition of state.definitions) {
		if (builtinNames.has(definition.name)) {
			errors.push({ name: definition.name, error: 'the name is taken by a built-in tool' });
			continue;
		}
		const { request } = definition;
		const method = request.method ?? 'GET';
		const resource = definition.resource ?? GRAPH_RESOURCE;
		tools.set(definition.name, {
			custom: true,
			definition: {
				name: definition.name,
				...(definition.title && { title: definition.title }),
				description: definition.description,
				inputSchema: definition.inputSchema ?? EMPTY_INPUT,
				annotations: { readOnlyHint: method === 'GET', openWorldHint: true, ...definition.annotations },
			},
			async run(args) {
				const graph = getGraphApiClient();
				if (!graph) return fail('The Microsoft Graph integration is not available yet. Is Teams signed in?');
				const url = renderUrl(request, args);
				const headers = Object.fromEntries(Object.entries(request.headers ?? {}).map(([key, value]) => [key, interpolate(value, args, false)]));
				const body = request.body === undefined || request.body === null ? undefined : renderBody(request.body, args);
				const options = { method, resource, headers, ...(body !== undefined && { body }) };
				return fromGraph(definition.paginate
					? await graph._collectAllPages(url, options)
					: await graph.makeRequest(url, options));
			},
		});
	}
	return { tools, errors };
}

module.exports = { CustomToolsFile, buildCustomTools, renderUrl, renderBody, DEFINITION_SCHEMA };
