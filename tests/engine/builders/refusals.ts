/** Assertions for files the engine must refuse: the right error, quickly. */
import { expect } from 'vitest';
import { InvalidFileError, type InvalidFileCode } from '../../../src/engine/common/errors';
import {
  DEFAULT_LIMITS,
  EngineLimitError,
  type LimitCode,
  type Limits,
} from '../../../src/engine/common/limits';
import { cpuMsSince, cpuStart } from './cpu-time';

/** Long enough to show nothing was expanded, short enough that a hang fails the test. */
export const QUICKLY_MS = 2000;
export const MB = 1024 * 1024;

/** The reason a read was refused, and how long it took. */
export async function refusal(read: () => unknown): Promise<{ error: unknown; ms: number }> {
  const started = cpuStart();
  try {
    await read();
  } catch (error) {
    return { error, ms: cpuMsSince(started) };
  }
  throw new Error('the file was read, not refused');
}

export async function expectLimit(read: () => unknown, code: LimitCode): Promise<EngineLimitError> {
  const { error, ms } = await refusal(read);
  expect(error).toBeInstanceOf(EngineLimitError);
  const limitError = error as EngineLimitError;
  expect(limitError.code).toBe(code);
  // over the limit, or the limit is not a number at all
  const { actual, limit } = limitError;
  expect(typeof limit !== 'number' || !(actual <= limit)).toBe(true);
  expect(ms).toBeLessThan(QUICKLY_MS);
  return limitError;
}

export async function expectInvalid(
  read: () => unknown,
  code: InvalidFileCode,
): Promise<InvalidFileError> {
  const { error, ms } = await refusal(read);
  expect(error).toBeInstanceOf(InvalidFileError);
  expect((error as InvalidFileError).code).toBe(code);
  expect((error as InvalidFileError).cause).toBeUndefined();
  expect(ms).toBeLessThan(QUICKLY_MS);
  return error as InvalidFileError;
}

/** Read options with some limits changed. */
export const limits = (overrides: Partial<Limits>): { limits: Limits } => ({
  limits: { ...DEFAULT_LIMITS, ...overrides },
});
