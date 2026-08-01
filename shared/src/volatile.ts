import type { VolatileContext } from './types';

export function createVolatileContext(now: number = Date.now()): VolatileContext {
  return { now };
}

export function volatileContextForVersion(version: number): VolatileContext {
  return { now: version };
}
