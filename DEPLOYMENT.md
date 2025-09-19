# Calendar Warden Deployment Guide

## 🎯 Simple Multi-Environment Setup

This project supports separate development and production deployments using a simple two-file approach, following the pattern from [sqrrrl's Apps Script TypeScript Rollup Starter](https://github.com/sqrrrl/apps-script-typescript-rollup-starter).

## 📁 Configuration Files

```
.clasp.json         # Production environment
.clasp.dev.json     # Development environment
```

## 🚀 Setup

### 1. One-time Authentication

```bash
clasp login
```

### 2. Configure Script IDs

**Production** (`.clasp.json`):

```json
{
  "scriptId": "YOUR_PRODUCTION_SCRIPT_ID",
  "projectId": "your-gcp-project-id",
  "rootDir": "./build"
}
```

**Development** (`.clasp.dev.json`):

```json
{
  "scriptId": "YOUR_DEVELOPMENT_SCRIPT_ID",
  "rootDir": "./build"
}
```

## 📅 Daily Workflow

```bash
# Deploy to production
npm run deploy

# Deploy to development
npm run deploy:dev
```

That's it! 🎉

## 🛠 Available Commands

| Command              | Description                       |
| -------------------- | --------------------------------- |
| `npm run deploy`     | Deploy to production environment  |
| `npm run deploy:dev` | Deploy to development environment |
| `npm run build`      | Build the project only            |
| `npm run check`      | Run all code quality checks       |

## 🏗 Build Process

Both deploy commands:

1. ✅ Run comprehensive code quality checks (`lint`, `format:check`, `type-check`)
2. ✅ Build the project with Rollup (bundles `src/` → `build/index.js`)
3. ✅ Copy required files (`appsscript.json`, `*.html`) to `build/`
4. ✅ Deploy to the appropriate Google Apps Script project

## 📝 Notes

- Uses the same Google account for both environments (most common setup)
- Production and development are separate Google Apps Script projects
- The `build/` directory contains the bundled output for deployment
- No credential switching needed - one `clasp login` works for both

## 🙏 Credits

This deployment approach follows the pattern from:

- **[sqrrrl's Apps Script TypeScript Rollup Starter](https://github.com/sqrrrl/apps-script-typescript-rollup-starter)** - Simple dual-config approach
- **[Official Google clasp documentation](https://github.com/google/clasp)** - Environment configuration via `clasp_config_project`
