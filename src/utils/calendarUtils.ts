import { ICSEvent, TaskInfo } from "../types";
import { CalendarProviderRegistry } from "../services/CalendarProvider";
import { ICSSubscriptionService } from "../services/ICSSubscriptionService";

export interface CollectedCalendarEvents {
	events: (ICSEvent & { provider: string })[];
	total: number;
	sources: Record<string, number>;
}

export function isEventInRange(
	event: ICSEvent,
	startDate: Date | null,
	endDate: Date | null
): boolean {
	if (!startDate && !endDate) {
		return true;
	}

	const eventStart = new Date(event.start);
	const eventEnd = event.end ? new Date(event.end) : eventStart;

	if (startDate && eventEnd < startDate) {
		return false;
	}
	if (endDate && eventStart > endDate) {
		return false;
	}

	return true;
}

export function getProviderFromSubscriptionId(subscriptionId: string): string {
	if (subscriptionId.startsWith("google-")) {
		return "google";
	}
	if (subscriptionId.startsWith("microsoft-")) {
		return "microsoft";
	}
	return "unknown";
}

/**
 * Build a set of external event IDs that are already represented by TaskNotes tasks.
 * - task.googleCalendarEventId links TaskNotes-exported Google events (raw provider event ID)
 * - task.icsEventId links imported external events (stores full ICSEvent IDs)
 */
export function buildLinkedExternalEventIds(tasks: TaskInfo[]): Set<string> {
	const linkedEventIds = new Set<string>();

	for (const task of tasks) {
		const rawGoogleEventId = task.googleCalendarEventId?.trim();
		if (rawGoogleEventId) {
			linkedEventIds.add(rawGoogleEventId);
		}

		const linkedIcsEventIds = task.icsEventId || [];
		for (const eventId of linkedIcsEventIds) {
			const trimmed = (eventId || "").trim();
			if (trimmed) linkedEventIds.add(trimmed);
		}
	}

	return linkedEventIds;
}

/**
 * Check whether an external provider event is already linked to a task.
 * Handles both full IDs and Google raw-event-ID links.
 */
export function isExternalEventLinkedToTask(
	event: Pick<ICSEvent, "id" | "subscriptionId" | "description">,
	linkedEventIds: Set<string>,
	tasks?: TaskInfo[]
): boolean {
	// Direct full-ID match (covers ICS/OAuth-linked events)
	if (linkedEventIds.has(event.id)) {
		return true;
	}

	// Google task sync stores raw event ID, while provider event uses full ID:
	// google-{calendarId}-{eventId}
	const prefix = `${event.subscriptionId}-`;
	if (event.id.startsWith(prefix)) {
		const rawEventId = event.id.slice(prefix.length);
		if (linkedEventIds.has(rawEventId)) {
			return true;
		}
	}

	// Fallback: detect TaskNotes-created external events via embedded obsidian:// link
	// in event description (when ID linkage is missing/stale).
	if (tasks?.length && event.description) {
		for (const task of tasks) {
			const encodedPath = encodeURIComponent(task.path);
			if (
				event.description.includes(`file=${encodedPath}`) ||
				event.description.includes(task.path)
			) {
				return true;
			}
		}
	}

	return false;
}

export function collectCalendarEvents(
	providerRegistry: CalendarProviderRegistry,
	icsService: ICSSubscriptionService | null,
	options: { start?: Date | null; end?: Date | null }
): CollectedCalendarEvents {
	const startDate = options.start ?? null;
	const endDate = options.end ?? null;

	const allEvents: (ICSEvent & { provider: string })[] = [];
	const sources: Record<string, number> = {};

	// Events from OAuth providers (Google, Microsoft)
	const providerEvents = providerRegistry.getAllEvents();
	for (const event of providerEvents) {
		const provider = getProviderFromSubscriptionId(event.subscriptionId);
		if (isEventInRange(event, startDate, endDate)) {
			allEvents.push({ ...event, provider });
			sources[provider] = (sources[provider] || 0) + 1;
		}
	}

	// Events from ICS subscriptions
	if (icsService) {
		const icsEvents = icsService.getAllEvents();
		for (const event of icsEvents) {
			if (isEventInRange(event, startDate, endDate)) {
				allEvents.push({ ...event, provider: "ics" });
				sources["ics"] = (sources["ics"] || 0) + 1;
			}
		}
	}

	// Sort events by start time
	allEvents.sort((a, b) => new Date(a.start).getTime() - new Date(b.start).getTime());

	return {
		events: allEvents,
		total: allEvents.length,
		sources,
	};
}
