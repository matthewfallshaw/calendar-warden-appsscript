import type { Capabilities } from '../capabilities';
import { GmailTags } from '../config/constants';
import { applyActions } from '../actions/apply';
import { makeBusy } from '../actions/make-busy';
import { makeFree } from '../actions/make-free';
import { escapeHtml, eventRefsIn } from '../actions/links';
import { reportError } from '../notifications/service';

/**
 * Check email account for flagged events.
 */
export function checkEmailAccount(caps: Capabilities): void {
  [GmailTags.MakeFree, GmailTags.MakeBusy].map((tag) => {
    // Search for events with TAG_MAKE_FREE or TAG_MAKE_BUSY
    let label = GmailApp.getUserLabelByName(tag);
    if (!label) {
      label = GmailApp.createLabel(tag);
    }
    const threads = label.getThreads();
    if (!threads || threads.length === 0) {
      return false;
    }
    const tagDone = tag === GmailTags.MakeFree ? GmailTags.MadeFree : GmailTags.MadeBusy;
    const action = tag === GmailTags.MakeFree ? makeFree : makeBusy;
    const labelDone = GmailApp.getUserLabelByName(tagDone) || GmailApp.createLabel(tagDone);
    // for all threads
    threads.map((thread) => {
      thread.getMessages().map((message) => {
        eventRefsIn(message.getBody()).forEach(({ calendarId, eventId }) => {
          // A failure is reported, not thrown, so the thread's label still moves on below.
          try {
            const event = caps.calendar.get(calendarId, eventId);
            if (!event) return;
            console.log(`email: processing ${tag} for event ${eventId}`);
            const updated = applyActions([action.action], event, caps);
            console.info({
              'From checkEmailAccount:':
                `${action.kind} applied to event ${updated.htmlLink} ` +
                `(from email subject:\"${message.getSubject()}\")`,
            });
          } catch (error: unknown) {
            reportError(
              `email-${tag}-${calendarId}-${eventId}`,
              `Applying the <strong>${tag}</strong> label to event ${escapeHtml(eventId)}`,
              error
            );
          }
        });
      });
      labelDone.addToThread(thread);
      label.removeFromThread(thread);
    });
    return true;
  });
}
