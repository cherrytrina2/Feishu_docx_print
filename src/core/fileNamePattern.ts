import { DEFAULT_FILE_NAME_PATTERN } from '../types';

export function resolveFileNamePattern(storedPattern: string | undefined, repeatConfig: unknown): string {
  const stored = storedPattern?.trim();
  let repeatPattern: string | undefined;
  try {
    const config = typeof repeatConfig === 'string' ? JSON.parse(repeatConfig) : repeatConfig;
    if (config && typeof config === 'object' && typeof (config as Record<string, unknown>).fileName === 'string') {
      repeatPattern = ((config as Record<string, string>).fileName).trim() || undefined;
    }
  } catch {
    // Invalid repeat config is reported by the normal config validator.
  }
  if (!stored || stored === DEFAULT_FILE_NAME_PATTERN) return repeatPattern ?? stored ?? DEFAULT_FILE_NAME_PATTERN;
  return stored;
}
