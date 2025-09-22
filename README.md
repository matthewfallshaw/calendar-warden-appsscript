# calendar-warden-appsscript

Automatically enforces calendar sharing rules by monitoring events and sending email notifications with one-click fixes when events aren't properly marked as free/busy

## Development

### Quick Start
```bash
npm install           # Install dependencies
npm run check         # Comprehensive code quality checks
clasp login           # One-time authentication
npm run deploy        # Deploy to production
npm run deploy:dev    # Deploy to development
```

📖 **See [DEPLOYMENT.md](./DEPLOYMENT.md) for multi-environment setup guide**

### Code Quality
This project uses modern development tools:
- **ESLint** for linting and error detection
- **Prettier** for consistent code formatting  
- **TypeScript** for type safety and compilation

#### Commands
```bash
npm run check         # Comprehensive check: lint + format + type check
npm run build         # Compile TypeScript
npm run lint          # Check for linting issues
npm run lint:fix      # Auto-fix linting issues
npm run format        # Format code with Prettier
npm run format:check  # Check formatting (no changes)
npm run type-check    # TypeScript type checking only
```

#### VS Code Setup
Install recommended extensions for the best development experience:
- ESLint
- Prettier - Code formatter
- TypeScript

All configuration is stored in project files (`.prettierrc`, `eslint.config.js`, `tsconfig.json`) - VS Code will automatically use these settings.

## Use

If events don't conform to your checks you'll get emails. The emails will contain action links that
allow you to fix the broken-ness.

## Config

```sh
clasp login
clasp create
clasp push
clasp open
```

File > Project properties > Script properties > + Add row >

    defaultCalendar: <default calendar to use>
    selfLink: <https://script.google.com/macros/s/script id from `clasp open`/dev>

### Calendar Rules

To add or modify calendar rules:

1. Go to the Google Apps Script editor for this project.
2. Navigate to Project Settings > Script Properties.
3. Add or update a property named `CALENDAR_RULES` with a JSON string of rules. Example:

   ```json
   [
     {
       "calendarId": "example@gmail.com",
       "summaryRegex": "👾 MIRI",
       "descriptionRegex": ".*",
       "action": "makeFree"
     }
   ]
   ```

   - `calendarId`: The ID of the calendar to apply the rule to.
   - `summaryRegex`: Regular expression to match against event summary. Leave empty to match any summary.
   - `descriptionRegex`: Regular expression to match against event description. Leave empty to match any description.
   - `action`: Either "makeFree" or "makeBusy".

4. Save the changes.

The script will validate the rules on each run and notify you via email if there are any issues.
