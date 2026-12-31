import { globSync, readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { contractNow } from './contract-now.ts'

const packages = fileURLToPath(new URL('../../../', import.meta.url)),
  published = giving({ refusals: Schema.Array(Schema.String) })
const said = (): readonly string[] =>
  globSync('{core,server}/src/**/*.ts', { cwd: packages })
    .filter((path) => !path.endsWith('.test.ts'))
    .flatMap((path) =>
      [...readFileSync(`${packages}${path}`, 'utf8').matchAll(/(?:refuse\(|refused: )'([a-z_]+)'/g)].flatMap(
        (found) => found[1] ?? [],
      ),
    )

describe('one word for one thing', () => {
  it('C05 says no only with words that the contract names, in every door', async () => {
    const { refusals } = Schema.decodeUnknownSync(published)(await contractNow()),
      known = new Set(refusals),
      used = new Set(said())
    expect(used.size).toBeGreaterThan(10)
    expect([...used].filter((word) => !known.has(word))).toEqual([])
  }, 600_000)
})
