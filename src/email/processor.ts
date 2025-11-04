// EventWithCalendarId type is used in function signatures
import { GmailTags } from '../config/constants';
import { getCalendarEvent } from '../calendar/events';
import { createSimpleAction, applyAction } from '../actions/utils';
import { ACTION_TYPE } from '../actions/registry';

/**
 * Check email account for flagged events.
 */
export function checkEmailAccount(): void {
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
    const labelDone = GmailApp.getUserLabelByName(tagDone) || GmailApp.createLabel(tagDone);
    // for all threads
    threads.map((thread) => {
      thread.getMessages().map((message) => {
        // assume threads have >0 messages
        const re = /data-calendar-id=\"([^\"]+)\" +data-event-id=\"([^\"]+)\"/g;
        const body = message.getBody();
        // find events
        let matches = re.exec(body);
        while (matches !== null) {
          const calendarId = matches[1];
          const eventId = matches[2];
          const event = getCalendarEvent(calendarId, eventId);
          // make free or busy and replace with TAG_MADE_FREE|BUSY label
          if (event) {
            if (tag === GmailTags.MakeFree) {
              console.log(`email: processing TAG_MAKE_FREE for event ${eventId}`);
              const action = createSimpleAction(ACTION_TYPE.makeFree);
              const result = applyAction(action, event);
              console.info({
                'From checkEmailAccount:':
                  `Event ${result.event.htmlLink} made free ` +
                  `(from email subject:\"${message.getSubject()}\")`,
              });
            } else {
              console.log(`email: processing TAG_MAKE_BUSY for event ${eventId}`);
              const action = createSimpleAction(ACTION_TYPE.makeBusy);
              const result = applyAction(action, event);
              console.info({
                'From checkEmailAccount:':
                  `Event ${result.event.htmlLink} made busy ` +
                  `(from email subject:\"${message.getSubject()}\")`,
              });
            }
          }
          matches = re.exec(body);
        }
      });
      labelDone.addToThread(thread);
      label.removeFromThread(thread);
    });
    return true;
  });
}
