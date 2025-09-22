// Entry point for Google Apps Script - imports only, no exports
// Import all modules and make functions globally available

// Import entry point functions (main triggers)
import * as entryPoints from './entry-points';

// Import web handlers 
import * as webHandlers from './web/handlers';

// Import web templates (for HTML generation)
import * as webTemplates from './web/templates';

// Make all functions globally available by assigning to globalThis
Object.assign(globalThis as object, {
  // Entry point functions
  ...entryPoints,
  // Web handlers
  ...webHandlers,
  // Web templates (for HTML)
  ...webTemplates,
});
