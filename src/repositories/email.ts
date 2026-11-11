import { randomUUID } from 'node:crypto';
import type { Database } from 'better-sqlite3';
import { defaultEmailSettings, validateEmailSettings, type EmailSettings } from '../domain/after-hours-email';

export type EmailStatus = 'skipped' | 'pending' | 'sending' | 'sent' | 'failed' | 'unknown' | 'account-review';
export interface EmailPayload { title: string; body: string; sourceUrls?: string[] }
export interface EmailRecord {
  key: string;
  createdAt: string;
  eligible: number;
  settingsVersion: string;
  recipient: string;
  payloadJson: string;
  status: EmailStatus;
  attempts: number;
  updatedAt: string;
  errorMessage: string | null;
}
const columns = `key, created_at AS createdAt, eligible, settings_version AS settingsVersion, recipient,
  payload_json AS payloadJson, status, attempts, updated_at AS updatedAt, error_message AS errorMessage`;

export function createEmailStore(db: Database) {
  return {
    settings(): EmailSettings & { version: string } {
      const row = db.prepare("SELECT value_json FROM settings WHERE key = 'afterHoursEmail'").get() as { value_json: string } | undefined;
      return row ? JSON.parse(row.value_json) : { ...defaultEmailSettings, version: 'initial' };
    },
    saveSettings(value: unknown, now: string) {
      const settings = { ...validateEmailSettings(value), version: randomUUID() };
      db.prepare(`INSERT INTO settings(key,value_json,updated_at) VALUES ('afterHoursEmail',?,?)
        ON CONFLICT(key) DO UPDATE SET value_json=excluded.value_json,updated_at=excluded.updated_at`).run(JSON.stringify(settings), now);
      return settings;
    },
    enqueue(input: { key: string; createdAt: string; eligible: boolean; settingsVersion: string; recipient: string; payload: EmailPayload }) {
      db.prepare(`INSERT OR IGNORE INTO email_outbox(key,created_at,eligible,settings_version,recipient,payload_json,status,updated_at)
        VALUES (?,?,?,?,?,?,?,?)`).run(input.key, input.createdAt, Number(input.eligible), input.settingsVersion,
        input.recipient, JSON.stringify(input.payload), input.eligible ? 'pending' : 'skipped', input.createdAt);
    },
    recent(): EmailRecord[] {
      return db.prepare(`SELECT ${columns} FROM email_outbox ORDER BY rowid DESC LIMIT 20`).all() as EmailRecord[];
    },
    claim(now: string, key?: string): EmailRecord | undefined {
      const cutoff = new Date(Date.parse(now) - 60_000).toISOString();
      return db.prepare(`UPDATE email_outbox SET status='sending', attempts=attempts+1, updated_at=? WHERE key = (
        SELECT key FROM email_outbox WHERE (? IS NULL OR key=?) AND (status='pending' OR (status='failed' AND attempts<3 AND updated_at<=?))
        ORDER BY created_at, rowid LIMIT 1) AND status IN ('pending','failed') RETURNING ${columns}`).get(now, key ?? null, key ?? null, cutoff) as EmailRecord | undefined;
    },
    finish(key: string, status: EmailStatus, now: string, errorMessage: string | null = null) {
      db.transaction(() => {
        const row = db.prepare(`UPDATE email_outbox SET status=?, updated_at=?, error_message=? WHERE key=? AND status='sending'
          RETURNING attempts`).get(status, now, errorMessage, key) as { attempts: number } | undefined;
        if (!row) throw new Error('寄信紀錄狀態已變更');
        db.prepare('INSERT INTO email_attempts(key,attempt,status,attempted_at,error_message) VALUES (?,?,?,?,?)')
          .run(key, row.attempts, status, now, errorMessage);
      })();
    },
    recoverInterrupted(now: string) {
      db.transaction(() => {
        const rows = db.prepare("SELECT key FROM email_outbox WHERE status='sending'").all() as { key: string }[];
        for (const row of rows) this.finish(row.key, 'unknown', now, '上次寄送中斷，結果未確認；請確認信箱後再決定是否重寄');
      })();
    },
    retryUnknown(key: string, recipient: string) {
      const result = db.prepare(`UPDATE email_outbox SET status='pending', error_message=NULL
        WHERE key=? AND recipient=? AND status IN ('unknown','account-review','failed')`).run(key, recipient);
      if (result.changes !== 1) throw new Error('僅能重試目前本人帳戶的待確認或失敗信件');
    },
  };
}
