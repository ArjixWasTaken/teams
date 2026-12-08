'use strict';

const { shared } = require('../control/contract');
const { validateCalendarRange } = require('../mqtt/calendarCommand');
const { NetworkCapture } = require('./networkCapture');

const NetworkCaptureDefaults = NetworkCapture.DEFAULT_HOSTS;

// The Teams call and presence commands come from the automation contract, so
// a command added there appears here too. get-calendar is served from Graph
// below, because over MCP it returns the events instead of publishing them.
const GRAPH_COMMANDS = new Set(['getCalendar']);

// MCP tool annotations per command. They are hints for the client, which can
// use them to decide what to confirm with the user.
const ANNOTATIONS = {
	getState: { readOnlyHint: true },
	toggleMute: { destructiveHint: false },
	mute: { destructiveHint: false, idempotentHint: true },
	unmute: { destructiveHint: false, idempotentHint: true },
	toggleVideo: { destructiveHint: false },
	toggleHandRaise: { destructiveHint: false },
	leaveCall: { destructiveHint: true },
	acceptAudio: { destructiveHint: false },
	acceptVideo: { destructiveHint: false },
	declineCall: { destructiveHint: true },
	setStatus: { destructiveHint: false, idempotentHint: true },
	resetStatus: { destructiveHint: false, idempotentHint: true },
};

const GUID = '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$';
const MAIL_FIELDS = 'id,subject,from,toRecipients,receivedDateTime,isRead,bodyPreview,webLink';

const toSnakeCase = (id) => id.replaceAll(/[A-Z]/g, (letter) => `_${letter.toLowerCase()}`);

function schemaFromArgs(args) {
	const properties = {};
	const required = [];
	for (const { name, type, description, values, pattern, required: isRequired } of args) {
		properties[name] = {
			type, description,
			...(values && { enum: values }),
			...(pattern && { pattern }),
		};
		if (isRequired) required.push(name);
	}
	return { type: 'object', properties, required, additionalProperties: false };
}

function text(value) {
	return typeof value === 'string' ? value : JSON.stringify(value, null, 2);
}

function ok(structured, summary) {
	return {
		content: [{ type: 'text', text: summary ?? text(structured) }],
		structuredContent: structured,
		isError: false,
	};
}

function fail(message) {
	return { content: [{ type: 'text', text: message }], isError: true };
}

// MCP structured content must be an object: wrap anything else.
const asObject = (value) => (value && typeof value === 'object' && !Array.isArray(value) ? value : { result: value ?? null });

// Graph results are { success, data } or { success: false, error, status }.
function fromGraph(result) {
	if (result?.success) return ok(asObject(result.data));
	const status = result?.status ? ` (HTTP ${result.status})` : '';
	return fail(`Microsoft Graph request failed${status}: ${result?.error ?? 'unknown error'}`);
}

function controlTools(getControl) {
	return Object.entries(shared.commands)
		.filter(([id]) => !GRAPH_COMMANDS.has(id))
		.map(([id, command]) => ({
			definition: {
				name: toSnakeCase(id),
				description: command.description,
				inputSchema: schemaFromArgs(command.args),
				annotations: { openWorldHint: false, readOnlyHint: false, ...ANNOTATIONS[id] },
			},
			async run(args) {
				const control = getControl();
				if (!control) return fail('Teams control is not available yet.');
				if (id === 'getState') return ok(control.getState());
				const dispatched = control[id](...command.args.map(({ name }) => args[name])) === true;
				return ok({ dispatched }, dispatched
					? 'Done.'
					: 'Nothing was done: Teams is already in that state, there is no call or ringing call to act on, or the Teams window is not ready.');
			},
		}));
}

function graphTools(getGraph) {
	const withGraph = (handler) => async (args) => {
		const graph = getGraph();
		if (!graph) return fail('The Microsoft Graph integration is not available yet. Is Teams signed in?');
		return handler(graph, args);
	};
	const calendar = shared.commands.getCalendar;

	return [
		{
			definition: {
				name: 'graph_get',
				description: 'Send a GET request to Microsoft Graph, or to another Microsoft API the Teams session can get a token for, and return the response. Use it to explore endpoints, for example /me/planner/tasks, before defining a tool for one in the tools file. A 401 or 403 means the Teams token lacks the permission.',
				inputSchema: {
					type: 'object',
					properties: {
						path: { type: 'string', minLength: 1, description: 'A path relative to https://graph.microsoft.com/v1.0 (for example /me/planner/tasks?$top=5), or an absolute https URL on the resource\'s host (for example https://graph.microsoft.com/beta/me).' },
						resource: { type: 'string', pattern: '^https://', description: 'The API the token is for; https://graph.microsoft.com when left out. A relative path for another resource is resolved against its origin.' },
						paginate: { type: 'boolean', description: 'Follow @odata.nextLink and merge every page into `value` (at most 50 pages).' },
					},
					required: ['path'], additionalProperties: false,
				},
				annotations: { readOnlyHint: true, openWorldHint: true },
			},
			run: withGraph(async (graph, { path, resource, paginate }) => {
				const options = { method: 'GET', ...(resource && { resource }) };
				return fromGraph(paginate ? await graph._collectAllPages(path, options) : await graph.makeRequest(path, options));
			}),
		},
		{
			definition: {
				name: 'get_calendar',
				description: 'List your calendar events between two dates, with recurring meetings expanded. Returns the Microsoft Graph calendarView response.',
				inputSchema: schemaFromArgs(calendar.args),
				annotations: { readOnlyHint: true, openWorldHint: true },
			},
			run: withGraph(async (graph, { startDate, endDate }) => {
				const invalid = validateCalendarRange(startDate, endDate);
				if (invalid) return fail(`Refused: ${invalid}.`);
				return fromGraph(await graph.getCalendarView(startDate, endDate));
			}),
		},
		{
			definition: {
				name: 'create_calendar_event',
				description: 'Create an event in your calendar. `event` is a Microsoft Graph event resource, for example {"subject": "...", "start": {"dateTime": "2026-12-09T10:00:00", "timeZone": "Europe/London"}, "end": {...}, "attendees": [...], "isOnlineMeeting": true}. Attendees are sent an invitation.',
				inputSchema: {
					type: 'object',
					properties: { event: { type: 'object', description: 'The Graph event resource to create.' } },
					required: ['event'], additionalProperties: false,
				},
				annotations: { readOnlyHint: false, destructiveHint: false, openWorldHint: true },
			},
			run: withGraph(async (graph, { event }) => fromGraph(await graph.createCalendarEvent(event))),
		},
		{
			definition: {
				name: 'update_calendar_event',
				description: 'Change an event in your calendar. `changes` holds only the Graph event properties to change.',
				inputSchema: {
					type: 'object',
					properties: {
						eventId: { type: 'string', description: 'The event id, as get_calendar returns it.' },
						changes: { type: 'object', description: 'The Graph event properties to change.' },
					},
					required: ['eventId', 'changes'], additionalProperties: false,
				},
				annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: true },
			},
			run: withGraph(async (graph, { eventId, changes }) => fromGraph(await graph.updateCalendarEvent(eventId, changes))),
		},
		{
			definition: {
				name: 'delete_calendar_event',
				description: 'Delete an event from your calendar. Deleting a meeting you organise cancels it for the attendees.',
				inputSchema: {
					type: 'object',
					properties: { eventId: { type: 'string', description: 'The event id, as get_calendar returns it.' } },
					required: ['eventId'], additionalProperties: false,
				},
				annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: true },
			},
			run: withGraph(async (graph, { eventId }) => fromGraph(await graph.deleteCalendarEvent(eventId))),
		},
		{
			definition: {
				name: 'get_profile',
				description: 'Get your own Microsoft 365 profile: name, email, job title and user id.',
				inputSchema: { type: 'object', properties: {}, required: [], additionalProperties: false },
				annotations: { readOnlyHint: true, openWorldHint: true },
			},
			run: withGraph(async (graph) => fromGraph(await graph.getUserProfile())),
		},
		{
			definition: {
				name: 'search_people',
				description: 'Search your organisation for people, ranked by how much you work with them. Each result has an `id`, the user id that send_chat_message takes.',
				inputSchema: {
					type: 'object',
					properties: {
						query: { type: 'string', description: 'A name, email address or part of one.' },
						top: { type: 'integer', minimum: 1, maximum: 50, description: 'How many results to return; 10 when left out.' },
					},
					required: ['query'], additionalProperties: false,
				},
				annotations: { readOnlyHint: true, openWorldHint: true },
			},
			run: withGraph(async (graph, { query, top }) => fromGraph(await graph.searchPeople(query, { top: top ?? 10 }))),
		},
		{
			definition: {
				name: 'send_chat_message',
				description: 'Send a plain-text message in your 1:1 Teams chat with someone. Teams opens that chat in the app window to find it; the chat must already exist.',
				inputSchema: {
					type: 'object',
					properties: {
						userId: { type: 'string', pattern: GUID, description: 'The recipient\'s user id, as search_people returns it.' },
						message: { type: 'string', minLength: 1, description: 'The message text.' },
					},
					required: ['userId', 'message'], additionalProperties: false,
				},
				annotations: { readOnlyHint: false, destructiveHint: false, openWorldHint: true },
			},
			run: withGraph(async (graph, { userId, message }) => {
				const result = await graph.sendChatMessageToUser({ userId }, message);
				return result?.success ? ok({ sent: true }, 'Message sent.') : fromGraph(result);
			}),
		},
		{
			definition: {
				name: 'list_mail',
				description: 'List messages from your mailbox, newest first, with a preview of each body.',
				inputSchema: {
					type: 'object',
					properties: {
						top: { type: 'integer', minimum: 1, maximum: 100, description: 'How many messages to return; 10 when left out.' },
						filter: { type: 'string', description: 'An OData $filter, for example "isRead eq false".' },
					},
					required: [], additionalProperties: false,
				},
				annotations: { readOnlyHint: true, openWorldHint: true },
			},
			run: withGraph(async (graph, { top, filter }) => fromGraph(await graph.getMailMessages({
				top: top ?? 10, select: MAIL_FIELDS, orderby: 'receivedDateTime desc', ...(filter && { filter }),
			}))),
		},
	];
}

function captureTools(capture) {
	const noArgs = { type: 'object', properties: {}, required: [], additionalProperties: false };
	return [
		{
			definition: {
				name: 'network_capture_start',
				description: 'Start recording the HTTP requests the Teams page makes, including the apps it embeds (such as Planner) and its workers. Clears earlier recordings. Credential headers and sign-in traffic bodies are never recorded. Ask the user to do the thing in Teams you want to observe, then call network_capture_list.',
				inputSchema: {
					type: 'object',
					properties: {
						hosts: { type: 'array', items: { type: 'string' }, description: `Hosts to record: exact names, *.domain patterns, or "*" for all. Default: ${NetworkCaptureDefaults.join(', ')}.` },
						includeBodies: { type: 'boolean', description: 'Also record text response bodies (up to 64 KiB each). Off by default.' },
						minutes: { type: 'integer', minimum: 1, maximum: 120, description: 'Stop on its own after this many minutes; 15 when left out.' },
					},
					required: [], additionalProperties: false,
				},
				annotations: { readOnlyHint: false, destructiveHint: false, openWorldHint: false },
			},
			async run(args) {
				const result = await capture.start(args);
				return result.ok ? ok(capture.status(), 'Capturing. Do the thing in Teams now, then call network_capture_list.') : fail(result.error);
			},
		},
		{
			definition: {
				name: 'network_capture_stop',
				description: 'Stop recording. What was recorded stays available to network_capture_list and network_capture_get until the next start.',
				inputSchema: noArgs,
				annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
			},
			async run() {
				capture.stop();
				return ok(capture.status());
			},
		},
		{
			definition: {
				name: 'network_capture_list',
				description: 'List recorded requests, oldest first: id, method, host, path with query, status, size, and which embedded target made it.',
				inputSchema: {
					type: 'object',
					properties: {
						filter: { type: 'string', description: 'Only requests whose URL contains this text (case-insensitive).' },
						method: { type: 'string', description: 'Only this HTTP method, for example POST.' },
						limit: { type: 'integer', minimum: 1, maximum: 1000, description: 'At most this many of the most recent matches; 100 when left out.' },
					},
					required: [], additionalProperties: false,
				},
				annotations: { readOnlyHint: true, openWorldHint: false },
			},
			async run(args) {
				return ok(capture.list(args));
			},
		},
		{
			definition: {
				name: 'network_capture_get',
				description: 'Get one recorded request in full: URL, headers (credentials redacted), request body, response status, headers and, if bodies were recorded, the response body.',
				inputSchema: {
					type: 'object',
					properties: { id: { type: 'integer', minimum: 1, description: 'The id network_capture_list returned.' } },
					required: ['id'], additionalProperties: false,
				},
				annotations: { readOnlyHint: true, openWorldHint: false },
			},
			async run({ id }) {
				const entry = capture.get(id);
				return entry ? ok(entry) : fail('No recorded request has that id.');
			},
		},
	];
}

function statusTool(getCustomToolsReport) {
	return {
		definition: {
			name: 'mcp_tools_status',
			description: 'Show the tools file (where custom tools are defined as API request templates), which custom tools loaded, and why any entry was skipped. Call it after editing the file. Clients see added tools after reconnecting to this server.',
			inputSchema: { type: 'object', properties: {}, required: [], additionalProperties: false },
			annotations: { readOnlyHint: true, openWorldHint: false },
		},
		async run() {
			return ok(getCustomToolsReport());
		},
	};
}

/**
 * The tools the MCP server offers. Graph tools are listed only when the
 * Graph API integration is enabled in the configuration.
 *
 * @param {object} deps
 * @param {() => object|null} deps.getControl - The TeamsControlService
 * @param {() => object|null} deps.getGraphApiClient - The GraphApiClient, created after the server starts
 * @param {object} deps.config - The app configuration
 * @param {object} [deps.capture] - The NetworkCapture behind the network_capture_* tools
 * @param {() => object} [deps.getCustomToolsReport] - Describes the tools file for mcp_tools_status
 * @returns {Map<string, { definition: object, run: (args: object) => Promise<object> }>}
 */
function createTools({ getControl, getGraphApiClient, config, capture = null, getCustomToolsReport = null }) {
	const tools = controlTools(getControl);
	if (config.graphApi?.enabled === true) tools.push(...graphTools(getGraphApiClient));
	if (capture) tools.push(...captureTools(capture));
	if (getCustomToolsReport) tools.push(statusTool(getCustomToolsReport));
	return new Map(tools.map((tool) => [tool.definition.name, tool]));
}

module.exports = { createTools, toSnakeCase, fromGraph, fail };
