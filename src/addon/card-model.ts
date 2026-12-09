import { CARD_ACTIONS } from '../actions/registry';
import type { UrlAction } from '../actions/Action';
import type { EventRef } from '../actions/links';
import { transparencyOf } from '../calendar/transparency';
import type { EventWithCalendarId } from '../types';
import { TRANSPARENCY } from '../types/rules';

/** What the add-on card shows for each event a message links to; CardService-free. */
export type EventRow =
  | {
      found: true;
      ref: EventRef;
      summary: string;
      start: string;
      state: string;
      buttons: CardButton[];
    }
  | { found: false; ref: EventRef };

/** `done`: the action would change nothing, because the event is already in that state. */
type CardButton = { text: string; actionKind: string; done: boolean };

type EventLookup = { ref: EventRef; event: EventWithCalendarId | null };

const STATE_LABEL = {
  [TRANSPARENCY.transparent]: 'Free',
  [TRANSPARENCY.opaque]: 'Busy',
} as const;

const CANCELLED = 'cancelled';
const NO_TITLE = '(no title)';
const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/** Plain text of a UrlAction's HTML fragment, e.g. "make <em>Free</em>" → "make Free". */
export function plainText(html: string): string {
  return html.replace(/<[^>]*>/g, '');
}

const DONE_MARK = '✓';

function capitalized(html: string): string {
  const text = plainText(html);
  return text.charAt(0).toUpperCase() + text.slice(1);
}

function cardButton(action: UrlAction, event: EventWithCalendarId): CardButton {
  const done = !action.action(event).dirty;
  return {
    text: done ? `${DONE_MARK} ${capitalized(action.doneMessage)}` : capitalized(action.linkText),
    actionKind: action.kind,
    done,
  };
}

export function summaryOf(event: EventWithCalendarId): string {
  return event.summary || NO_TITLE;
}

/** "Thu 10 Dec 09:05" in the event's own offset, or "Fri 11 Dec (all day)". */
function formatStart(event: EventWithCalendarId): string {
  const dateTime = event.start?.dateTime;
  const date = dateTime?.slice(0, 10) ?? event.start?.date;
  if (!date) {
    return '';
  }
  const [year, month, day] = date.split('-').map(Number);
  const weekday = DAYS[new Date(Date.UTC(year, month - 1, day)).getUTCDay()];
  const when = dateTime ? dateTime.slice(11, 16) : '(all day)';
  return `${weekday} ${day} ${MONTHS[month - 1]} ${when}`;
}

export function eventRows(lookups: EventLookup[]): EventRow[] {
  return lookups.map(({ ref, event }): EventRow => {
    if (!event || event.status === CANCELLED) {
      return { found: false, ref };
    }
    return {
      found: true,
      ref,
      summary: summaryOf(event),
      start: formatStart(event),
      state: STATE_LABEL[transparencyOf(event)],
      buttons: CARD_ACTIONS.map((action) => cardButton(action, event)),
    };
  });
}
