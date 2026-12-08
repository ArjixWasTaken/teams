'use strict';

const { shared } = require('../control/contract');
const { validateCalendarRange } = require('../mqtt/calendarCommand');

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

// Graph results are { success, data } or { success: false, error, status }.
function fromGraph(result) {
	if (result?.success) return ok(result.data ?? {});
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

/**
 * The tools the MCP server offers. Graph tools are listed only when the
 * Graph API integration is enabled in the configuration.
 *
 * @param {object} deps
 * @param {() => object|null} deps.getControl - The TeamsControlService
 * @param {() => object|null} deps.getGraphApiClient - The GraphApiClient, created after the server starts
 * @param {object} deps.config - The app configuration
 * @returns {Map<string, { definition: object, run: (args: object) => Promise<object> }>}
 */
function createTools({ getControl, getGraphApiClient, config }) {
	const tools = controlTools(getControl);
	if (config.graphApi?.enabled === true) tools.push(...graphTools(getGraphApiClient));
	return new Map(tools.map((tool) => [tool.definition.name, tool]));
}

module.exports = { createTools, toSnakeCase };
