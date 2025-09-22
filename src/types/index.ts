// Re-export all types for easy importing
export * from './calendar';
export * from './http';
export * from './rules';

// Common utility type used throughout the codebase
export type Result<T, E> = { ok: true; value: T } | { ok: false; error: E };
