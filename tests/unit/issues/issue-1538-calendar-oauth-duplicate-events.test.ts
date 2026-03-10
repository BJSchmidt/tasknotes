import { buildLinkedExternalEventIds, isExternalEventLinkedToTask } from '../../../src/utils/calendarUtils';

describe('Issue #1538 - Calendar OAuth Integration duplicates synced tasks', () => {
	it('should treat Google OAuth events linked from tasks as duplicates', () => {
		const tasks: any[] = [
			{ path: 'Tasks/task-a.md', title: 'Task A', googleCalendarEventId: 'event-abc123' },
		];

		const linkedIds = buildLinkedExternalEventIds(tasks);

		// Google service event IDs are fully-qualified as: google-{calendarId}-{eventId}
		const googleProviderEvent = {
			id: 'google-primary-event-abc123',
			subscriptionId: 'google-primary',
		};

		expect(isExternalEventLinkedToTask(googleProviderEvent as any, linkedIds)).toBe(true);
	});

	it('should treat OAuth events linked through icsEventId as duplicates', () => {
		const tasks: any[] = [
			{ path: 'Tasks/task-a.md', title: 'Task A', icsEventId: ['google-primary-event-abc123'] },
		];

		const linkedIds = buildLinkedExternalEventIds(tasks);

		const googleProviderEvent = {
			id: 'google-primary-event-abc123',
			subscriptionId: 'google-primary',
		};

		expect(isExternalEventLinkedToTask(googleProviderEvent as any, linkedIds)).toBe(true);
	});

	it('should detect task-linked events via embedded obsidian URL when IDs are missing', () => {
		const tasks: any[] = [
			{ path: 'Tasks/Client Follow-up.md', title: 'Client Follow-up' },
		];

		const linkedIds = buildLinkedExternalEventIds(tasks);
		const encodedPath = encodeURIComponent('Tasks/Client Follow-up.md');

		const providerEventWithLink = {
			id: 'google-primary-unrelated-id',
			subscriptionId: 'google-primary',
			description: `Open task: <a href="obsidian://open?vault=MyVault&file=${encodedPath}">Open in Obsidian</a>`,
		};

		expect(isExternalEventLinkedToTask(providerEventWithLink as any, linkedIds, tasks as any)).toBe(true);
	});

	it('should not hide unrelated Google OAuth events', () => {
		const tasks: any[] = [
			{ path: 'Tasks/task-a.md', title: 'Task A', googleCalendarEventId: 'event-abc123' },
		];

		const linkedIds = buildLinkedExternalEventIds(tasks);

		const unrelatedProviderEvent = {
			id: 'google-primary-event-xyz999',
			subscriptionId: 'google-primary',
		};

		expect(isExternalEventLinkedToTask(unrelatedProviderEvent as any, linkedIds)).toBe(false);
	});
});
