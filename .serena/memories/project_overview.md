# Calendar Warden - Project Overview

## Purpose
Google Apps Script (GAS) project that monitors shared calendars and enforces configurable rules. Sends email notifications for non-compliant events and provides action links to fix them. Single-user project (Matt, Bellroy co-founder) — backward compatibility is not a concern.

## Tech Stack
- **Language**: TypeScript (strict mode, ES2019 target)
- **Runtime**: Google Apps Script (synchronous — no async runtime)
- **Build**: Rollup (bundles to single file for GAS compatibility)
- **Deploy**: clasp CLI
- **Testing**: Vitest + jsdom
- **Validation**: Zod (v4) for schema parsing
- **Linting**: ESLint + Prettier
- **Dependencies**: fast-deep-equal, json-stable-stringify

## Architecture
```
src/
├── types/          # Type definitions (EventWithCalendarId, Rule, etc.)
├── config/         # Constants and GAS properties access
├── utils/          # Helpers, templates, formatting, validation
├── rules/          # Rule system: schema (Zod), recursive-matcher, storage
├── actions/        # Action definitions: makeFree, makeBusy, removeAlerts, notify, sync
├── calendar/       # Calendar events fetching and processor
├── email/          # Email sending and Gmail label processing
├── notifications/  # Nag system (deduplication, cleanup)
├── web/            # Web handlers (doGet) and HTML templates
├── entry-points.ts # GAS trigger functions
└── index.ts        # Entry point (imports only, no exports — GAS/Rollup limitation)
```

## Key Design Patterns
- **Action Registry**: All actions registered in `src/actions/registry.ts`, types auto-derived
- **Recursive Matchers**: `and`/`or`/`not` combinators for rule matching
- **Zod schemas**: Actions defined as Zod schemas that parse config → Action functions
- **Current action pattern**: `transform()` + `sideEffect()` (being migrated to Jobs pattern)

## Active Refactoring (see refactoring_plan.md)
Phase 2 next: Introduce Capabilities interface to abstract IO for testability.
