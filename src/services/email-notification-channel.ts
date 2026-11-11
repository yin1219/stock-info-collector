import type { NotificationChannel } from './notification-delivery';
import type { NotificationMessage } from './notification-messages';

export function createEmailNotificationChannel(deps: {
  windows: NotificationChannel;
  capture(key: string, payload: NotificationMessage, createdAt: string): Promise<void>;
  onFailure(error: unknown): void;
}): NotificationChannel {
  return {
    send: message => deps.windows.send(message),
    async created(key, message, createdAt) {
      // Persist the local intent before completion, while network work runs independently.
      try { await deps.capture(key, message, createdAt); }
      catch (error) { deps.onFailure(error); }
    },
  };
}
