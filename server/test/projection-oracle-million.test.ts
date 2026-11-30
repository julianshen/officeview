/**
 * The million-row fixture's `visible-only` projection, part by part, against the oracle frozen before large-open-speed
 * Part B (`fixtures/projection-oracle-million.json`; see `scripts/large-open-speed/capture-million-oracle.ts`). It is
 * the fixture the strip was made faster for, and the main oracle leaves it out.
 */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { captureMillion, MILLION_ORACLE_PATH, type MillionOracle } from '../../scripts/large-open-speed/capture-million-oracle'

const frozen = JSON.parse(readFileSync(MILLION_ORACLE_PATH, 'utf8')) as MillionOracle

test('oneMillionSort projects under visible-only to the frozen parts and diagnostics', async () => {
  const now = await captureMillion()
  // A changed fixture builder is not a projection change: say which one moved.
  expect(now.input, 'oneMillionSort() bytes changed; re-capture the oracle at a reference commit').toBe(frozen.input)
  expect(now.parts).toEqual(frozen.parts)
  expect(now.diagnostics).toEqual(frozen.diagnostics)
}, 180_000)
