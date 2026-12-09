# Calendar Warden

A Google Apps Script that watches your Google Calendars and applies rules to upcoming events: make them free or busy, remove their alerts, copy them to other calendars, or email you about them. Notification emails let you fix an event with one click.

## Acting on a notification

Each notification email links to the events it is about. For each event you can:

- click an action link (handled by the script's web app);
- use the Gmail add-on's **Free** / **Busy** buttons, shown beside the open email;
- apply the Gmail label `free-calendar-event` or `busy-calendar-event` to the email; `checkEmail` applies it and relabels the thread `calendar-event-made-free` / `calendar-event-made-busy`.

Every change is recorded on the event, in a `[[ Calendar Warden actions: … ]]` block at the end of its description.

## Setup

1. `npm install`, then `clasp login`.
2. Create an Apps Script project (`clasp create`, or reuse one) and put its `scriptId` in `.clasp.json`. For a separate development project, put its `scriptId` in `.clasp.dev.json` and use `npm run deploy:dev`; that project can't run Gmail-scoped code, because Google blocks those scopes on Apps Script's default Cloud project.
3. `npm run deploy` (see [Deploying](#deploying)).
4. In the Apps Script editor, **Deploy > New deployment > Web app**. Note the deployment ID and URL.
5. **Project Settings > Script Properties**:
   - `rules`: the rules JSON (see [Rules](#rules)).
   - `defaultCalendar`: the calendar `checkCalendars` processes.
   - `selfLink`: the web app URL from step 4. Action links in emails point here.
6. **Triggers**: add installable triggers for the functions in `src/entry-points.ts`:
   - `checkCalendars`: time-driven.
   - `checkCalendarFromChangeEvent`: "From calendar, Calendar updated", one per calendar to watch.
   - `checkEmail`: time-driven, if you use the Gmail labels.
   - `clearOldNagTimestamps`: time-driven.
7. **Gmail add-on**: **Deploy > Test deployments > Install**. The add-on then appears in Gmail's side panel.

## Rules

`rules` is a JSON array. Each rule has:

- `name`: shown in notifications.
- `calendarId`: a regex matched against the event's calendar ID.
- `matcher`: `summaryRegex`, `descriptionRegex` and/or `transparency` (`"opaque"` = busy, `"transparent"` = free), combinable with `and`, `or` and `not`.
- `actions`: applied in order. Kinds are `makeFree`, `makeBusy`, `removeAlerts`, `notify` and `sync`; each is defined, with its options, in `src/actions/`.
- `continue` (optional): if `true`, later rules are also tried. Otherwise the first matching rule is the last.

```json
[
  {
    "name": "Handle reserved slots",
    "calendarId": ".*",
    "matcher": {
      "descriptionRegex": "reserved (personal|work|board)"
    },
    "actions": [
      {
        "kind": "makeFree"
      },
      {
        "kind": "sync",
        "targetCalendars": ["personal@example.com", "work@example.com", "board@example.org"],
        "summaryTemplate": "Reserved",
        "descriptionTemplate": "",
        "transparency": "opaque"
      }
    ],
    "continue": false
  },
  {
    "name": "Notify on blocking family events",
    "calendarId": "family@example.com",
    "matcher": {
      "transparency": "opaque"
    },
    "actions": [
      {
        "kind": "notify",
        "template": "<p>Event <strong>{{event.summary}}</strong> on {{calendar.name}} is blocking your time.</p>\n<p>{{action.makeFree.link}} if this shouldn't block your availability, or {{action.makeBusy.link}} to confirm it should.</p>",
        "subject": "Family calendar: {{event.summary}} is blocking"
      }
    ],
    "continue": true
  }
]
```

`target-rules.json` is a fuller example, checked by the test suite. Template placeholders are listed in `templateContext` (`src/actions/notify.ts`) and `buildSyncContext` (`src/actions/sync.ts`); an unknown placeholder is left in the text as written.

Invalid rules are reported by email; the valid ones still run.

## Deploying

`npm run deploy` runs `npm run check`, bundles `src/` into `build/index.js`, and `clasp push`es it. Triggers and the test-deployed add-on run the pushed code at once.

The web app serves a fixed version. Publish a new one by updating the existing deployment in place, so its URL (`selfLink`, and every link in past emails) keeps working:

```sh
clasp create-version "description"
clasp update-deployment <deploymentId> -V <version>
```

`clasp list-deployments` shows the deployment ID.

## Development

`npm run check` runs lint, formatting, type checks, tests, the unused-export check and the TODO check. The other scripts are in `package.json`.

## Limitations

- Only a calendar's next 50 events are processed.
- `sync` looks for an existing copy among the target calendar's next 50 events, so a busier target calendar can get duplicate copies.
- `sync` never deletes a copy, even when its source is deleted or stops matching.
- Recurring events are processed instance by instance, and `sync` copies each instance as its own event.
