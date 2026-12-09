import { escapeHtml } from '../actions/links';
import { sendEmail } from '../email/sender';
import { NOTIFIABLE_KIND } from '../types/rules';
import type { Notifiable } from '../types';
import { NAG_INTERVAL_MS, NAG_PROPERTY_PREFIX } from '../config/constants';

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
  sendBatchedEmail(notifications);
  updateNagTimestamps(notifications);

  console.log(`Sent ${notifications.length} notifications in batch`);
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
