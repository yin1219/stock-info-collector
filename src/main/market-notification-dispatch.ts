import type { createRepositories } from '../repositories';
import { deliverOutboxNotification, type NotificationChannel } from '../services/notification-delivery';

export function queueMarketNotification(deps: {
  repositories: ReturnType<typeof createRepositories>;
  channel: NotificationChannel;
  now: () => string;
}) {
  return (key: string, title: string, body: string): Promise<void> => {
    const createdAt = deps.now();
    const payload = { title, body, route: { type: 'market-records' as const } };
    const dedupeKey = `market:${key}`;
    const job = deps.repositories.transaction(() => {
      const run = deps.repositories.jobRuns.start({ kind: 'market-record-notification', idempotencyKey: dedupeKey, startedAt: createdAt });
      deps.repositories.notificationOutbox.enqueue({ jobRunId: run.id, dedupeKey, channel: 'windows-toast',
        payloadJson: JSON.stringify(payload), createdAt });
      return run;
    });
    return deliverOutboxNotification({ repositories: deps.repositories, channel: deps.channel, now: deps.now }, {
      jobRunId: job.id, dedupeKey, channel: 'windows-toast', payload,
    }).then(result => {
      deps.repositories.jobRuns.finish(job.id, { status: result.status === 'sent' ? 'complete' : 'failed',
        finishedAt: deps.now(), summary: { notificationStatus: result.status }, errorMessage: result.errorMessage });
    });
  };
}
