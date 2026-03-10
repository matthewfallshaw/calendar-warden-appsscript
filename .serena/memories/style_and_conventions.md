# Code Style and Conventions

## TypeScript
- Strict mode enabled, all strict checks on
- Always include types (noImplicitAny, noImplicitReturns, noUnusedLocals, noUnusedParameters)
- ES2019 target for GAS compatibility

## Naming
- Never use history-documenting suffixes (no `V2`, `New`, `Post-refactor`)
- Name for purpose, not process

## Policies (from CLAUDE.md)
- **P1**: Dual logging — event mutations must update both extendedProperties and description log block, BEFORE IO
- **P2**: Errors must surface as Notifiable items via nags system
- **P3**: Notifications must include CalendarWarden signature
- **P4**: Clean Actions — new actions only touch action definition + registry
- **P5**: No magic strings — use constants/enums for all string literals in types/comparisons
- **P6**: Test-Driven Development — write tests FIRST for pure functions
- **P7**: Replace, then prune — don't delete before replacing

## Formatting
- Prettier configured via `.prettierrc`
- ESLint configured via `eslint.config.cjs`

## Testing
- Vitest with jsdom environment
- Test helpers in `test/helpers/` (mocks.ts, factories.ts)
- 127 tests across 10 test files

## Important Notes
- GAS is synchronous — no async runtime, avoid async/await
- Entry point (src/index.ts) can only import, no exports
- No backward compatibility concerns — single user project
- Always run `npm run check` before completing work
