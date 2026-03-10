## 7) Recurring Events

**Note:** This section documents the intended design for recurring event sync. Implementation is deferred to future work.

**Glossary (Google terminology)**

- **Recurring event (series/master):** An event with a `recurrence` array (e.g., `RRULE:...`).
- **Instance:** A materialized occurrence from a series. Appears when calling `events.list` with `singleEvents=true` or `events.instances`. Carries `recurringEventId` and `originalStartTime`.
- **Exception instance:** An instance whose fields diverge from its master (edited, moved, or cancelled). A cancelled instance has `status: 'cancelled'`.
- **Note:** The `recurrence` array holds rules (RRULE/RDATE/EXDATE), **not** instances. For series with no end date, the rule has no `UNTIL`/`COUNT`; the API returns **only instances within your requested time window**, not an infinite list.

### 7.1 Fetch Strategy

- When processing events we will have collected some number of upcoming events (say 50) that may include multiple **instances** of the same **master** recurring event (`recurringEventId`) and may or may not include the **master**. For this reason we suggest caching fetched master instances to avoid duplicated fetching.
- Always fetch the **master** when we encounter an instance (with caching).
- Always sync the **master** from the source to the destination. When we first sync the master from source to destination, it will create its own instances in the destination calendar. We must then find those created instances and match instances from source to destination (updating extended properties source id in each).
- Check each instance

Note: This may or may not work and requires further research. For infinite recurring events we can't find and update all instances. How do exceptions work? Do extended properties added to the master propagate to instances? It might work to add the (source) `recurringEventId` to the master, and have only exceptions matched by their individual ids…

---
