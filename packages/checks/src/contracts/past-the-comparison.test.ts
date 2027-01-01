import { Ajv2020 } from 'ajv/dist/2020.js'
import { beforeAll, describe, expect, it } from 'vitest'
import { Contract } from '@office/server'
import { Schema } from 'effect'
import { contractWith } from './changed-contract.ts'
import { contractNow } from './contract-now.ts'
import { givesDifferently, takesDifferently } from './differences.ts'
import type { Step } from './planned-changes.ts'
import { roomToGrow } from './room-to-grow.ts'
import type { SavedContract } from './saved-contract.ts'

const Shape = Schema.Record(Schema.String, Schema.Unknown),
  reply = 'actions/fetch/reply',
  cells = `${reply}/properties/cells/items/items`
const object = (properties: object, required: readonly string[] = []): object => ({
  type: 'object',
  properties,
  required,
  additionalProperties: false,
})
const kind = (...words: readonly string[]): object =>
    words.length === 1 ? { type: 'string', const: words[0] } : { type: 'string', enum: words },
  limit = (usual: number): object => ({ type: 'integer', default: usual })
const worst = (found: readonly { readonly level: string; readonly why: string }[]): string =>
  found
    .filter((d) => d.level === 'breaks')
    .map((d) => d.why)
    .join('. ')

describe('what outside reviewers got past the comparison of contracts', () => {
  let saved: SavedContract
  beforeAll(async () => {
    saved = await contractNow()
  }, 60_000)

  it('K15 stops at a field of a reply that belongs to no kind of reply', () => {
    const with_ = (...steps: readonly Step[]): readonly string[] => roomToGrow(contractWith(saved, steps)),
      text = { type: 'string' }
    expect(with_({ at: `${reply}/properties/speakerNotes`, set: text })).toEqual([
      expect.stringContaining('speakerNotes belongs to no kind of reply'),
    ])
    expect(with_({ at: `${cells}/properties/speakerNotes`, set: text })).toEqual(
      expect.arrayContaining([expect.stringContaining('speakerNotes belongs to no kind of reply')]),
    )
    expect(with_({ at: `${reply}/properties/what/x-known`, add: 'speakerNotes' })).toEqual([
      expect.stringContaining('does not say what comes with "speakerNotes"'),
    ])
    expect(with_({ at: 'actions/fetch/input/properties/what/enum', add: 'speakerNotes' })).toEqual([
      expect.stringContaining('speakerNotes does not say who may have it'),
    ])
    expect(
      with_(
        { at: `${reply}/properties/speakerNotes`, set: text },
        { at: `${reply}/x-forms/forms/content`, add: 'speakerNotes?' },
      ),
    ).toEqual([])
    expect(new Contract().check('fetch', { ...outline, speakerNotes: 'Say it slowly' })).toEqual([
      'fetch.speakerNotes is not in the contract',
    ])
  })
  const outline = {
    id: 'a_1',
    type: 'deck',
    what: 'outline',
    revision: 1,
    outline: [],
    request: 'q_1',
    seen: 's',
    generation: 'g1',
  }
  it('K16 sends no cell that holds a value and an error, or neither', () => {
    const { outline: _, ...rest } = outline,
      problems = (cell: object): readonly string[] =>
        new Contract().check('fetch', { ...rest, what: 'content', cells: [[cell]] })
    expect(problems({ state: 'typed', value: 42 })).toEqual([])
    expect(problems({ state: 'calculated', error: '#REF!', formula: '=A1' })).toEqual([])
    for (const cell of [
      { state: 'typed', value: 42, error: '#REF!' },
      { state: 'calculated', value: null, error: '#REF!' },
      { state: 'saved', value: '', error: '' },
      { state: 'calculated' },
      { state: 'may_be_old', lastKnown: 1, value: 2 },
      { state: 'missing', value: 0 },
      { state: 'typed', value: 42, lastKnown: 41 },
      { state: 'new' },
    ])
      expect([cell, problems(cell).length]).not.toEqual([cell, 0])
  })
  it('K17 writes only schemas that the standard allows', () => {
    const judge = new Ajv2020({ strict: false }),
      all = [
        ...Object.entries(saved.actions).flatMap(
          ([name, a]) =>
            [
              [`${name} takes`, a.input],
              [`${name} gives`, a.reply],
            ] as const,
        ),
        ...Object.entries(saved.edits).flatMap(([type, list]) =>
          list.map((e) => [`${type} ${e.name}`, e.input] as const),
        ),
        ...Object.entries(saved.browser),
        ...Object.values(saved.recorded).flatMap((steps) =>
          Object.entries(steps).map(([name, s]) => [name, s.stored] as const),
        ),
      ]
    const wrong = all.flatMap(([name, schema]) =>
      judge.validateSchema(Schema.decodeUnknownSync(Shape)(schema)) === true
        ? []
        : [`${name} ${judge.errorsText(judge.errors)}`],
    )
    expect(all.length).toBeGreaterThan(300)
    expect(wrong).toEqual([])
    for (const bad of [{ allOf: [] }, { properties: { a: { anyOf: [] } } }, { type: 'text' }, { required: ['a', 'a'] }])
      expect(judge.validateSchema(bad)).toBe(false)
  })
  it('K18 takes no name of a field that could be read as a place', () => {
    const was = object({ filters: object({ limit: limit(50) }), 'filters.limit': limit(5) }),
      is = object({ filters: object({ limit: limit(1) }), 'filters.limit': limit(5) })
    expect(worst(takesDifferently(was, is))).toContain('letters and digits')
    for (const name of ['filters.limit', 'list[]', '|give', '*', 'a b', ''])
      for (const compared of [takesDifferently, givesDifferently])
        expect(
          worst(compared(object({ [name]: { type: 'string' } }), object({ [name]: { type: 'number' } }))),
        ).toContain('letters and digits')
    expect(
      roomToGrow(
        contractWith(saved, [{ at: 'actions/search/input/properties/filters.limit', set: { type: 'integer' } }]),
      ),
    ).toEqual([expect.stringContaining('letters and digits')])
    expect(
      worst(
        takesDifferently(
          object({ filters: object({ limit: limit(50) }) }),
          object({ filters: object({ limit: limit(1) }) }),
        ),
      ),
    ).toContain('the default was 50 and is now 1')
  })
  it('K44 compares the defaults of every variant that still takes an old request', () => {
    const give = object({ kind: kind('give'), limit: limit(50) }, ['kind']),
      take = object({ kind: kind('take'), from: { type: 'string' } }, ['kind', 'from']),
      was = { anyOf: [give, take] }
    const after = (...choices: readonly object[]): string => worst(takesDifferently(was, { anyOf: choices }))
    expect(after(object({ kind: kind('give', 'grant'), limit: limit(1) }, ['kind']), take)).toContain(
      'the default was 50 and is now 1',
    )
    expect(after(object({ kind: { type: 'string' }, limit: limit(1) }, ['kind']), take)).toContain(
      'the default was 50 and is now 1',
    )
    expect(after(give, object({ kind: kind('give', 'grant'), limit: limit(1) }, ['kind']), take)).toContain(
      'the default was 50 and is now 1',
    )
    expect(after(object({ kind: kind('give', 'grant') }, ['kind']), take)).not.toBe('')
    expect(
      worst(
        takesDifferently(give, { anyOf: [object({ kind: kind('give', 'grant'), limit: limit(1) }, ['kind']), take] }),
      ),
    ).toContain('the default was 50 and is now 1')
    expect(after(object({ kind: kind('give', 'grant'), limit: limit(50) }, ['kind']), take)).toBe('')
    expect(after(give, take, object({ kind: kind('lend') }, ['kind']))).toBe('')
  })
})
