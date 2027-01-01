import { describe, expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { giving, reads, taking } from './action.ts'
import { readAs } from './read-as.ts'
import * as offered from '../public.ts'
import { defineEdit, defineInverse, undoWith, type Inverse } from './edit.ts'
import { named } from './exactly.ts'
import { Amount, idIn, lastingId, listOf, record } from './ids.ts'
import { placeFrom } from './place.ts'
import type { MustBeReadonly, MustBeRecordable } from './recordable.ts'
import { isRefusal } from './refusal.ts'
import { defineType } from './type.ts'

const RowId = lastingId('RowId', 'r_'),
  Rows = record({ rows: listOf(RowId) }),
  Nothing = record({})
type Rows = typeof Rows.Type
interface Reader {
  readonly count: number
}
interface Writer extends Reader {
  readonly add: (by: number) => void
}
function counter(count: number): Writer {
  let now = count
  return {
    get count() {
      return now
    },
    add: (by) => {
      now += by
    },
  }
}
const touches = () => [{ writes: placeFrom('sheet'), what: 'content' }] as const
const restoreRows: Inverse<Reader, Writer, 'restoreRows', Rows> = defineInverse<Reader, Writer>()({
  name: 'restoreRows',
  version: 1,
  stored: Rows,
  refuses: [],
  check: () => undefined,
  touches,
  apply: (file, rows) => {
    file.add(rows.rows.length)
    return undoWith(restoreRows, rows)
  },
})
const deleteRows = defineEdit<Reader, Writer>()({
  name: 'deleteRows',
  version: 1,
  role: 'editor',
  says: 'Deletes rows',
  input: taking({ rows: Schema.Array(Schema.String) }),
  stored: Rows,
  refuses: ['deleted'],
  check: () => undefined,
  touches,
  resolve: (_file, input) => Schema.decodeUnknownSync(Rows)(input),
  apply: (file, rows) => {
    file.add(-rows.rows.length)
    return undoWith(restoreRows, rows)
  },
  example: { rows: ['r_1'] },
})
const restoreNothing: Inverse<Reader, Writer, 'restoreNothing', typeof Nothing.Type> = defineInverse<Reader, Writer>()({
  name: 'restoreNothing',
  version: 1,
  stored: Nothing,
  refuses: [],
  check: () => undefined,
  touches,
  apply: () => undoWith(restoreNothing, {}),
})
const recalculate = defineEdit<Reader, Writer>()({
  name: 'recalculate',
  version: 1,
  role: 'editor',
  says: 'Works everything out again',
  input: taking({}),
  stored: Nothing,
  refuses: [],
  check: () => undefined,
  touches,
  resolve: () => ({}),
  apply: () => undoWith(restoreNothing, {}),
  example: {},
})
const changing = (value: unknown, to: object) => () => {
  if (typeof value !== 'object' || value === null) throw new Error('There is nothing to change')
  Object.assign(value, to)
}
const fieldsOf = (schema: object): unknown =>
  'fields' in schema
    ? schema.fields
    : 'schema' in schema && Schema.isSchema(schema.schema)
      ? fieldsOf(schema.schema)
      : 'none'
const isFixed = (schema: object): boolean => {
  const fields = fieldsOf(schema)
  return typeof fields === 'object' && Object.isFrozen(fields)
}

describe('what defines an edit, an action and a type', () => {
  it('K03 offers nobody a way to carry out a stored edit without its check', () => {
    expect(Object.keys(offered).filter((name) => /replay|step/i.test(name))).toEqual([])
    const file = counter(1),
      ready = deleteRows.confirm(file, { rows: 'all' })
    expect(isRefusal(ready)).toBe(true)
    expect(file.count).toBe(1)
  })
  it('K04 lets nobody give an undo, an edit or a refusal another name', () => {
    const file = counter(1),
      undo = undoWith(deleteRows, Schema.decodeUnknownSync(Rows)({ rows: ['r_1'] })),
      ready = deleteRows.confirm(file, { rows: ['r_1'] })
    expect(changing(undo, { edit: 'restoreRows' })).toThrow(TypeError)
    expect(changing(undo, { recorded: { rows: [] } })).toThrow(TypeError)
    expect(() => Object.defineProperty(undo, 'edit', { value: 'restoreRows' })).toThrow(TypeError)
    expect(() => {
      Object.setPrototypeOf(undo, { edit: 'restoreRows' })
    }).toThrow(TypeError)
    expect(changing(undo.recorded, { rows: [] })).toThrow(TypeError)
    expect([undo.edit, undo.version, undo.recorded]).toEqual(['deleteRows', 1, { rows: ['r_1'] }])
    if (isRefusal(ready)) throw new Error(ready.message)
    expect(changing(ready, { edit: 'restoreRows' })).toThrow(TypeError)
    expect(changing(ready.touches, [{ writes: 'other' }])).toThrow(TypeError)
    expect(changing(deleteRows, { name: 'restoreRows' })).toThrow(TypeError)
  })
  it('K40 fixes every definition all the way down when it is made', () => {
    const role = { history: 'editor' } as const,
      action = reads({
        role: 'viewer',
        does: 'Reads',
        roles: { ...role },
        input: taking({
          id: Schema.String,
          parts: Schema.Union([Schema.Struct({ of: Schema.Literals(['a', 'b']) }), Schema.String]),
        }),
        reply: giving({ list: Schema.Array(Schema.Struct({ at: Schema.String })) }),
      })
    expect(changing(action, { kind: 'writes' })).toThrow(TypeError)
    expect(changing(action.roles, { history: 'viewer' })).toThrow(TypeError)
    expect(changing(action.input.fields, { id: Schema.Unknown })).toThrow(TypeError)
    expect(changing(action.reply.schema.fields.list.value.fields, { at: Schema.Unknown })).toThrow(TypeError)
    expect(changing(action.input.fields.parts.members, [Schema.Unknown])).toThrow(TypeError)
    const type = defineType<Reader, Writer>()({
      name: 'rows',
      edits: [deleteRows, recalculate],
      inverses: [restoreRows],
      empty: () => new Uint8Array(),
      open: () => counter(0),
      save: () => new Uint8Array(),
      overlaps: () => true,
      settle: () => undefined,
      putResults: () => undefined,
    })
    expect(changing(type, { name: 'others' })).toThrow(TypeError)
    expect(changing(type.edits, [recalculate])).toThrow(TypeError)
    for (const part of [deleteRows.refuses, deleteRows.example, type.inverses])
      expect(changing(part, [restoreRows])).toThrow(TypeError)
    expect(Result.isSuccess(readAs(deleteRows.input, { rows: ['r_1'] }))).toBe(true)
    for (const action2 of Object.values(offered.actions))
      expect([
        Object.isFrozen(action2),
        isFixed(action2.input),
        isFixed(action2.reply),
        'roles' in action2 ? Object.isFrozen(action2.roles) : true,
      ]).toEqual([true, true, true, true])
  })
  it('K38 accepts an edit that needs no fields', () => {
    const file = counter(1),
      ready = recalculate.prepare(
        file,
        {},
        {
          ids: { next: () => 'x1' },
          author: 'u_1',
          now: '2026-12-19T00:00:00.000Z',
          linked: () => undefined,
          upload: () => undefined,
        },
      )
    if (isRefusal(ready)) throw new Error(ready.message)
    expect([ready.edit, ready.recorded]).toEqual(['recalculate', {}])
    expect(isRefusal(ready.run(file))).toBe(false)
    type Refuses<T> = unknown extends MustBeRecordable<T> ? false : true
    const refuses: readonly [
      Refuses<typeof Nothing.Type>,
      Refuses<{ readonly name: string }>,
      Refuses<Readonly<Record<string, boolean>>>,
    ] = [false, true, true]
    expect(refuses).toEqual([false, true, true])
    type Takes<Given, Asked> = Given extends Asked ? true : false
    type Recorded = Parameters<typeof undoWith<Writer, typeof Nothing.Type>>[1]
    const takes: readonly [
      Takes<{}, Recorded>,
      Takes<{ readonly wrong: 123 }, Recorded>,
      Takes<'text', Recorded>,
      Takes<{ readonly wrong: 123 }, typeof Nothing.Type>,
      Takes<'text', typeof Nothing.Type>,
    ] = [true, false, false, false, false]
    expect(takes).toEqual([true, false, false, false, false])
    expect(Result.isFailure(readAs(Nothing, { wrong: 123 }))).toBe(true)
  })
  it('K38 names the entries of a list by an ID [cap:WORK-K1]', () => {
    const Heights = named(RowId, Amount),
      heights: typeof Heights.Type = readAs(Heights, { r_1: 12 }).pipe(Result.getOrThrow)
    expect(heights).toEqual({ r_1: 12 })
    expect(Result.isFailure(readAs(Heights, { 'Revenue!C14': 12 }))).toBe(true)
  })
  it('K35 takes nothing that could be changed later as the state of a file or as a recorded edit', () => {
    type Refuses<T> = unknown extends MustBeReadonly<T> ? false : true
    const words = new Set<string>()
    const one = {
      cache: Schema.Record(Schema.String, Schema.mutableKey(Schema.Finite)),
      bytes: Schema.Uint8Array,
      at: Schema.Date,
      all: Schema.Array(Schema.Struct({ one: Schema.mutable(Schema.Array(Schema.Finite)) })),
      seen: Schema.ReadonlyMap(
        Schema.String,
        Schema.declare((value): value is typeof words => value instanceof Set),
      ),
      inside: Schema.Struct({ two: Schema.mutableKey(Schema.Finite) }),
    } as const
    type In<K extends keyof typeof one> = { readonly [P in K]: (typeof one)[P]['Type'] }
    const loose: readonly [
      Refuses<In<'cache'>>,
      Refuses<In<'bytes'>>,
      Refuses<In<'at'>>,
      Refuses<In<'all'>>,
      Refuses<In<'seen'>>,
      Refuses<In<'inside'>>,
    ] = [true, true, true, true, true, true]
    const fine: readonly [
      Refuses<{ readonly cache: Readonly<Record<string, number>> }>,
      Refuses<{ readonly all: ReadonlyMap<string, readonly number[]> }>,
      unknown extends MustBeRecordable<Rows> ? false : true,
    ] = [false, false, false]
    expect([...loose, ...fine]).toEqual([true, true, true, true, true, true, false, false, false])
  })
})
describe('reading an ID', () => {
  for (const text of ['r_1', 'r_a0Z', 'r_', 'r_a-b', 'r_1\n', ' r_1', 'x_1', 'R_1', '', 'r_é', 'r_1 r_2'])
    it(`F12 takes ${JSON.stringify(text)} exactly when the schema takes it`, () => {
      const read = readAs(RowId, text)
      expect(idIn(RowId, 'r_', text)).toBe(Result.isSuccess(read) ? read.success : undefined)
    })
})
