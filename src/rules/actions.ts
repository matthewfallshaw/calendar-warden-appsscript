import type { EventWithCalendarId, Actions, Report, Action } from '../types';
import { TransparencyAction } from '../types';
import { ACTION_MAKE_FREE, ACTION_MAKE_BUSY } from '../config/constants';
import { patchCalendarEvent } from '../calendar/events';

export function applyActions(event: EventWithCalendarId, actions: Actions): EventWithCalendarId {
  if (actions.removeAlerts) {
    event = removeAlerts([event])[0];
    Logger.log(`event: ${event.id} alerts removed by rule`);
  }
  if (actions.transparency === TransparencyAction.MakeFree) {
    Logger.log(`event: ${event.id} rule applying makeFree action`);
    event = makeEventBeFree(event).event;
  } else if (actions.transparency === TransparencyAction.MakeBusy) {
    Logger.log(`event: ${event.id} rule applying makeBusy action`);
    event = makeEventBeBusy(event).event;
  }
  return event;
}

/**
 * Change state of event.
 */
export function makeEventBe(action: Action, event: EventWithCalendarId): Report {
  let report: Report;
  switch (action) {
    case ACTION_MAKE_FREE:
      report = makeEventBeFree(event);
      break;
    case ACTION_MAKE_BUSY:
      report = makeEventBeBusy(event);
      break;
    default:
      throw new Error(
        'Unrecognised action `' +
          action +
          '`; I know how to `' +
          ACTION_MAKE_FREE +
          '` and `' +
          ACTION_MAKE_BUSY +
          '`. ' +
          `"${action}"` +
          ' | ' +
          event
      );
  }

  return report;
}

function makeEventBeFree(event: EventWithCalendarId): Report {
  let message: string;
  let dirty = false;

  if (event.transparency === 'transparent') {
    message = 'already <em>free</em>';
  } else {
    dirty = true;
    event.transparency = 'transparent';
    message = 'made <em>free</em>';
    Logger.log(`event: ${event.id} made free`);
  }
  if (event.description) {
    if (event.description.match(/\[busy\]/)) {
      dirty = true;
      event.description = event.description.replace(/\n?\[busy\]/, '');
      message = message + ' (<code>[busy]</code> removed from description)';
      Logger.log(`event: ${event.id} [busy] tag removed from description`);
    }
  }

  const patchedEvent: EventWithCalendarId = dirty ? patchCalendarEvent(event) : event;

  const report: Report = { event: patchedEvent, message };

  return report;
}

function makeEventBeBusy(event: EventWithCalendarId): Report {
  let message: string;
  let dirty = false;

  if (event.transparency === 'opaque') {
    message = 'already <em>busy</em>';
  } else {
    dirty = true;
    event.transparency = 'opaque';
    message = 'made <em>busy</em>';
    Logger.log(`event: ${event.id} made busy`);
  }
  if (event.description && event.description.match(/\[busy\]/)) {
    message += ' (<code>[busy]</code> already present in description)';
  } else {
    dirty = true;
    event.description = event.description ? event.description + '\n[busy]' : '[busy]';
    Logger.log(`event: ${event.id} [busy] tag added to description`);
  }

  const patchedEvent: EventWithCalendarId = dirty ? patchCalendarEvent(event) : event;
  const report: Report = { event: patchedEvent, message };

  return report;
}

/**
 * Remove alerts from events.
 */
function removeAlerts(events: EventWithCalendarId[]): EventWithCalendarId[] {
  return events.map((event) => {
    if (event.reminders) {
      event.reminders.useDefault = false;
      delete event.reminders;
    } else {
      event.reminders = { useDefault: false };
    }
    const patchedEvent = patchCalendarEvent(event);
    return patchedEvent;
  });
}
