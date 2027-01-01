import { ownData, UserText } from '@office/core'
import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { foreignFile } from './foreign-file.ts'

const Row = Schema.Struct({ height: Schema.Finite })

describe('a file that somebody else made', () => {
  it('N05 refuses a file with a value that no such file has, however the value was read [cap:SDK-LOCAL-BATCH]', () => {
    for (const read of [
      () => UserText.make('a'.repeat(10_000_001)),
      () => ownData(Row)({ height: Number.NaN }),
      () => Schema.decodeUnknownSync(Row)({}),
    ])
      expect(foreignFile<unknown>(read)).toHaveProperty('refused', 'invalid')
  })
  it('N05 lets a failure of our own through, and gives back what could be read [cap:SDK-LOCAL-BATCH]', () => {
    expect(() => foreignFile(() => new Uint8Array(-1))).toThrow(RangeError)
    expect(foreignFile(() => 'Rent')).toBe('Rent')
  })
})
