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
See `CLAUDE.md` § Architecture.
