import { sendEmail } from '../email/sender';
import type { Notifiable } from '../types';

/**
 * Add a notification to be sent via email
 */
export function addNotification(notification: Notifiable): void {
  // For now, we'll send notifications immediately
  // In the future, this could queue them for batch sending
  /* TODO:
  No. We want to collect all of the Notifiables, every time we run, then we want to test-filter that
  list of Notifiables, to see if any of them are either new or (were last notified long enough ago
  that they are) due to be notified, and if any are, then we want to send a single email that
  notifies all of the notifiables (then update all of their notification timestamps). That means
  that each Notifiable should contain a text fragment for inclusion in the email, and a `type` (so
  that the email can group the notifiables by type).
  */
  sendNotification(notification);
}

/**
 * Send a notification via email
 */
// TODO: No. This function must take a list of Notifiables, organise them by type, then send a
// single email, grouped by type, including the CalendarWarden signature.
function sendNotification(notification: Notifiable): void {
  try {
    sendEmail(notification.emailBody, {
      'Content-Type': 'text/html; charset=UTF-8',
      Subject: notification.message,
      To: Session.getActiveUser().getEmail(),
    });

    console.log(`Notification sent: ${notification.message}`);
  } catch (error) {
    console.error('Failed to send notification:', error);
    // Don't throw error here to prevent cascading failures
  }
}
