# Suggested Commands

## Standard Workflow
```bash
npm run check      # Full verification: lint + format + type-check + test + unused exports + TODOs
npm run deploy     # check + build + clasp push
```

## Individual Commands
```bash
npm run lint           # ESLint
npm run lint:fix       # ESLint auto-fix
npm run format         # Prettier auto-format
npm run format:check   # Prettier check only
npm run type-check     # TypeScript type checking (tsc --noEmit)
npm run test           # Vitest run (all tests)
npm run test:watch     # Vitest watch mode
npm run test:ui        # Vitest UI
npm run check:unused   # ts-unused-exports
npm run check:todos    # Find TODO comments
npm run build          # Rollup build
```

## Deployment
```bash
clasp push    # Deploy to Google Apps Script
clasp open    # Open in Apps Script editor
```

## System Utilities
- Shell: fish
- Package manager: npm
- Git available
- Platform: macOS (Darwin)
- User prefers `uv` for Python, `nix` for system deps — no global installs
