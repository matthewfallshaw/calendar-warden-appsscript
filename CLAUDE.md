# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a Google Apps Script project that monitors shared calendars and automatically enforces calendar rules. The application sends email notifications when events don't comply with configured rules and provides action links to fix non-compliant events.

## Architecture

- **Main Script**: `Code.ts` - Single TypeScript file containing all logic
- **Web Interface**: `Index.html` and `Stylesheet.html` - HTML templates for web responses
- **Configuration**: Rules stored in Google Apps Script properties, accessed via `PropertiesService.getScriptProperties()`
- **Event Processing**: Processes calendar events through configurable rules with regex matching on summary/description
- **Email Integration**: Uses Gmail API to send notifications and process tagged emails

## Development Commands

### Standard Development Workflow
```bash
npm run check     # Comprehensive checks: lint + format + type check
npm run format    # Format code with Prettier
npm run deploy    # Run checks, build, and deploy to Google Apps Script
```

### Individual Commands
```bash
# Comprehensive checks
npm run check         # All checks: lint + format + type check

# Individual verification
npm run lint          # ESLint issues only
npm run format:check  # Prettier formatting check only
npm run type-check    # TypeScript type checking only

# Code fixes
npm run lint:fix      # Auto-fix ESLint issues
npm run format        # Auto-format with Prettier

# Build and deployment
npm run build         # TypeScript compilation: npx tsc
clasp push            # Deploy to Google Apps Script
clasp open            # Open in Apps Script editor
```

### Project Setup (for new deployments)
```bash
clasp login
clasp create
clasp push
clasp open
```

## Code Architecture

### Core Data Types
- `EventWithCalendarId`: Extended Google Calendar event with calendar ID
- `Rule`: Contains `matcher` (regex patterns) and `actions` (what to do with matching events)
- `Report`: Event processing result with message
- `RequestParameters`: Web request parameters (calendarId, eventId, action)

### Key Functions
- `checkAndFixCalendar()`: Main processing function that applies rules to calendar events
- `checkEmailAccount()`: Processes Gmail labels to find events needing action
- `doGet()`: Web app entry point for handling action links from emails
- `makeEventBe()`: Changes event transparency (free/busy) based on action

### Configuration
- Rules stored in `CALENDAR_RULES_PROPERTY` script property as JSON array
- Each rule has matcher (calendarId, summaryRegex, descriptionRegex) and actions (removeAlerts, transparency)
- Uses `defaultCalendar` property for primary calendar monitoring

### Error Handling
- Uses `Result<T, E>` type for error handling
- Invalid rules are validated and users are notified via email
- Nag properties prevent spam by tracking notification timestamps

## Development Setup

### Required Tools
- Node.js and npm
- clasp CLI (`npm install -g @google/clasp`)
- VS Code (recommended) with extensions:
  - ESLint (`dbaeumer.vscode-eslint`)
  - Prettier (`esbenp.prettier-vscode`)
  - TypeScript (`ms-vscode.vscode-typescript-next`)

### Code Quality Tools
- **ESLint**: Linting and error detection (configured in `eslint.config.js`)
- **Prettier**: Code formatting (configured in `.prettierrc`)
- **TypeScript**: Type checking and compilation (configured in `tsconfig.json`)

All tools read their configuration from project files - VS Code will automatically use these settings.

## Important Notes

- This project uses Google Apps Script APIs (Calendar, Gmail, Properties)
- All calendar operations use the Advanced Calendar Service (v3)
- Events are fetched with `MAX_EVENTS_TO_FETCH = 50` limit
- TypeScript compilation outputs to current directory (outDir: ".")
- ES6 modules are not supported in Google Apps Script - code must remain in single file