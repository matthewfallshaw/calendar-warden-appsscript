# Calendar Warden

Calendar Warden keeps a person's calendars consistent with rules they write, and tells them when something needs their attention.

## Language

**Context**:
One area of the person's life with its own calendar and its own colleagues, e.g. personal, Bellroy, MIRI.
_Avoid_: Account, workspace

**Reserved block**:
Time held for one context: free (or absent) on that context's calendar, busy on every other context's calendar.
_Avoid_: Reserved slot, hold

**Copy**:
An event Calendar Warden keeps on one calendar to mirror a source event on another.
_Avoid_: Synced event, mirror, duplicate

**Notifiable**:
Something the person should hear about: an invalid rule, a failure, or a rule's `notify` action.
_Avoid_: Alert, warning

**Nag**:
The email that lists every notifiable that is new or hasn't been sent recently.
_Avoid_: Digest, reminder
