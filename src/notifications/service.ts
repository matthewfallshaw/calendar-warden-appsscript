import { escapeHtml } from '../actions/links';
import { sendEmail } from '../email/sender';
import { NOTIFIABLE_KIND } from '../types/rules';
import type { Notifiable } from '../types';
import {
  NAG_INTERVAL_MS,
  NAG_PROPERTY_PREFIX,
  UNSENT_NOTIFICATIONS_PROPERTY,
} from '../config/constants';

// In-memory collection of notifications for batching
let pendingNotifications: Notifiable[] = [];

/**
 * Add a notification to the batch queue
 */
export function addNotification(notification: Notifiable): void {
  pendingNotifications.push(notification);
}

/**
 * Queue an error notification (P2). `what` is HTML naming what failed; the error's message is
 * escaped. Give failures of the same thing the same `id`, so the nag interval dedupes them.
 */
export function reportError(id: string, what: string, error: unknown): void {
  const reason = error instanceof Error ? error.message : String(error);
  addNotification({
    kind: NOTIFIABLE_KIND.runtimeError,
    id,
    message: `<p>${what} failed: ${escapeHtml(reason)}</p>`,
    timestamp: new Date(),
  });
}

/**
 * Process and send batched notifications
 * Should be called at the end of each script run
 */
export function processBatchedNotifications(): void {
  const raisedHere = pendingNotifications.length > 0;
  pendingNotifications = withUnsent(pendingNotifications);
  if (pendingNotifications.length === 0) {
    return;
  }

  // Statement view: if ANY notification needs sending, send ALL of them
  // so the user gets a complete picture of outstanding issues.
  const anyNeedsSending = pendingNotifications.some(shouldSendNotification);

  if (!anyNeedsSending) {
    console.log(`Skipping ${pendingNotifications.length} notifications (recently sent)`);
    pendingNotifications = [];
    return;
  }

  // Send ALL pending notifications; nag only once they are sent, so a failure retries next run.
  const notifications = pendingNotifications;
  pendingNotifications = [];
  try {
    sendBatchedEmail(notifications);
  } catch (error) {
    keepUnsent(notifications);
    // Only resending kept errors failed: that is no reason to fail this run (a click, say).
    if (raisedHere) throw error;
    console.error('Resending kept notifications failed; keeping them for the next run:', error);
    return;
  }
  updateNagTimestamps(notifications);
  PropertiesService.getScriptProperties().deleteProperty(UNSENT_NOTIFICATIONS_PROPERTY);

  console.log(`Sent ${notifications.length} notifications in batch`);
}

/**
 * Most bytes of unsent notifications to keep; a Script Property value holds at most 9 KB
 * (https://developers.google.com/apps-script/guides/services/quotas#current_limitations).
 */
const MAX_UNSENT_BYTES = 8000;

function utf8Bytes(text: string): number {
  let bytes = 0;
  for (const char of text) {
    const code = char.codePointAt(0) ?? 0;
    bytes += code < 0x80 ? 1 : code < 0x800 ? 2 : code < 0x10000 ? 3 : 4;
  }
  return bytes;
}

/**
 * The notifications, plus the errors an earlier run failed to send, which wait in a Script
 * Property so they outlive that run's execution. A run's own notification replaces a kept one
 * with the same id.
 */
function withUnsent(notifications: Notifiable[]): Notifiable[] {
  const stored = PropertiesService.getScriptProperties().getProperty(UNSENT_NOTIFICATIONS_PROPERTY);
  if (!stored) return notifications;
  const unsent = (JSON.parse(stored) as Notifiable[]).map((n) => ({
    ...n,
    timestamp: new Date(n.timestamp),
  }));
  const ids = new Set(notifications.map((n) => n.id));
  return [...unsent.filter((n) => !ids.has(n.id)), ...notifications];
}

/**
 * Keep the errors a send failed on, for the next run; the oldest go first if they won't fit.
 * Other notifications are left out: runs raise them again while their cause lasts, and an error
 * may happen only once.
 */
function keepUnsent(notifications: Notifiable[]): void {
  let kept = notifications.filter((n) => n.kind === NOTIFIABLE_KIND.runtimeError);
  while (kept.length > 0 && utf8Bytes(JSON.stringify(kept)) > MAX_UNSENT_BYTES)
    kept = kept.slice(1);
  PropertiesService.getScriptProperties().setProperty(
    UNSENT_NOTIFICATIONS_PROPERTY,
    JSON.stringify(kept)
  );
}

/** Script Property holding when we last nagged about this; clearOldNagTimestamps prunes them. */
function nagKey(notification: Notifiable): string {
  return `${NAG_PROPERTY_PREFIX}${notification.id}`;
}

/**
 * Check if a notification should be sent (not recently nagged)
 */
function shouldSendNotification(notification: Notifiable): boolean {
  const scriptProperties = PropertiesService.getScriptProperties();
  const lastNagTime = scriptProperties.getProperty(nagKey(notification));

  if (!lastNagTime) {
    return true; // First time - send notification
  }

  const now = Date.now();
  return now - Number(lastNagTime) > NAG_INTERVAL_MS;
}

/**
 * Send a single email with all notifications grouped by type
 */
function sendBatchedEmail(notifications: Notifiable[]): void {
  // Group notifications by kind
  const groupedNotifications = notifications.reduce(
    (groups, notification) => {
      if (!groups[notification.kind]) {
        groups[notification.kind] = [];
      }
      groups[notification.kind].push(notification);
      return groups;
    },
    {} as Record<string, Notifiable[]>
  );

  // Build email content
  let emailBody = '<h2>CalendarWarden Notifications</h2>\n\n';

  // Section titles for each notification kind
  const KIND_TITLES: Record<string, string> = {
    [NOTIFIABLE_KIND.jsonParseError]: 'Configuration Errors',
    [NOTIFIABLE_KIND.ruleValidationError]: 'Rule Validation Errors',
    [NOTIFIABLE_KIND.eventNotification]: 'Event Notifications',
    [NOTIFIABLE_KIND.runtimeError]: 'Errors',
  };

  // Add sections for each notification kind
  Object.entries(groupedNotifications).forEach(([kind, notifs]) => {
    const typeTitle = KIND_TITLES[kind] || 'Other Notifications';

    emailBody += `<h3>${typeTitle}</h3>\n`;
    notifs.forEach((notification) => {
      emailBody += `<div style="margin-bottom: 1em; padding: 1em; border-left: 3px solid #ccc;">\n`;
      // Use details for rich HTML content, fallback to message if details not provided
      emailBody += notification.details || notification.message;
      emailBody += `\n</div>\n`;
    });
    emailBody += '\n';
  });

  const subject =
    notifications.length === 1
      ? 'CalendarWarden Notification'
      : `CalendarWarden: ${notifications.length} notifications`;

  try {
    sendEmail(emailBody, {
      'Content-Type': 'text/html; charset=UTF-8',
      Subject: subject,
      To: Session.getActiveUser().getEmail(),
    });
  } catch (error) {
    console.error('Failed to send batched notifications:', error);
    throw error;
  }
}

/**
 * Update nag timestamps for sent notifications
 */
function updateNagTimestamps(notifications: Notifiable[]): void {
  const scriptProperties = PropertiesService.getScriptProperties();
  const now = Date.now().toString();

  notifications.forEach((notification) => {
    scriptProperties.setProperty(nagKey(notification), now);
  });
}
