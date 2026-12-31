import { Ajv2020 } from 'ajv/dist/2020.js'
import { beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { contractNow } from './contract-now.ts'
import { givesDifferently, takesDifferently } from './differences.ts'
import { changedSomewhere, Random, valueOf } from './random-changes.ts'
import type { SavedContract } from './saved-contract.ts'

const Shape = Schema.Record(Schema.String, Schema.Unknown)
const judge = new Ajv2020({ strict: false, validateFormats: false, validateSchema: false })
const bare = (schema: unknown): string =>
  JSON.stringify(schema, (name, value: unknown) =>
    name === 'description' || name === 'default' || name === '$schema' ? undefined : value,
  )

describe('random changes, judged by somebody else', () => {
  let saved: SavedContract
  beforeAll(async () => {
    saved = await contractNow()
  }, 600_000)
  it('C09 never calls a change safe when the library that MCP clients use finds a request or a reply that no longer fits', () => {
    const random = new Random(7),
      inputs = [
        ...Object.values(saved.actions).map((a) => a.input),
        ...Object.values(saved.edits)
          .flat()
          .map((e) => e.input),
      ],
      replies = Object.values(saved.actions).map((a) => a.reply),
      count = { safe: 0, breaks: 0, proven: 0, tried: 0 },
      wrong: unknown[] = []
    for (let i = 0; i < 1_800; i++) {
      const isInput = random.below(3) > 0,
        was = random.one(isInput ? inputs : replies),
        is = changedSomewhere(was, random)
      if (bare(was) === bare(is)) continue
      const breaks = (isInput ? takesDifferently(was, is) : givesDifferently(was, is)).some(
          (d) => d.level === 'breaks',
        ),
        [writes, reads] = isInput ? [was, is] : [is, was],
        mayWrite = judge.compile(Schema.decodeUnknownSync(Shape)(JSON.parse(bare(writes)))),
        canRead = judge.compile(Schema.decodeUnknownSync(Shape)(JSON.parse(bare(reads))))
      let example: unknown
      for (let n = 0; n < 40 && example === undefined; n++) {
        const value = valueOf(writes, random)
        if (!mayWrite(value)) continue
        count.tried++
        if (!canRead(value)) example = value
      }
      if (breaks) count.breaks++
      else count.safe++
      if (example !== undefined) count.proven++
      if (example !== undefined && !breaks) wrong.push([bare(was).slice(0, 300), JSON.stringify(example).slice(0, 300)])
    }
    expect(wrong.slice(0, 3)).toEqual([])
    expect(count.safe).toBeGreaterThan(150)
    expect(count.proven).toBeGreaterThan(150)
    expect(count.tried).toBeGreaterThan(10_000)
  }, 600_000)
})
