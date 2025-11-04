// Re-export all types for easy importing
export * from './calendar';
export * from './http';
export * from './rules';

// Common utility type used throughout the codebase
export type Result<T, E> = { ok: true; value: T } | { ok: false; error: E };

/* TODO:
Separating out types into their own directory is a coherent approach, but we
seem to be doing that inconsistently, with many type declarations in other
directories. We should be consistent about this, either having all types here,
or removing this directory (to minimise developer surprise).
*/
