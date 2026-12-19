import { describe, expect, it } from 'vitest'
import { z } from 'zod'
import * as offered from '../public.ts'
import { reads } from './action.ts'
import { defineEdit, defineInverse, undoWith, type Inverse } from './edit.ts'
import { idIn, lastingId, listOf, record } from './ids.ts'
import { placeFrom } from './place.ts'
import type { MustBeReadonly, MustBeRecordable } from './recordable.ts'
import { isRefusal } from './refusal.ts'
import { defineType } from './type.ts'

const RowId = lastingId('RowId', 'r_'), Rows = record({ rows: listOf(RowId) }), Nothing = record({})
type Rows = z.infer<typeof Rows>
interface Reader { readonly count: number }
interface Writer extends Reader { readonly add: (by: number) => void }
function counter(count: number): Writer { let now = count; return { get count() { return now }, add: (by) => { now += by } } }
const touches = () => [{ writes: placeFrom('sheet'), what: 'content' }] as const
const restoreRows: Inverse<Reader, Writer, 'restoreRows', Rows> = defineInverse<Reader, Writer>()({ name: 'restoreRows', version: 1, stored: Rows, refuses: [], check: () => undefined, touches, apply: (file, rows) => { file.add(rows.rows.length); return undoWith(restoreRows, rows) } })
const deleteRows = defineEdit<Reader, Writer>()({
  name: 'deleteRows', version: 1, role: 'editor', says: 'Deletes rows', input: z.strictObject({ rows: z.array(z.string()) }), stored: Rows, refuses: ['deleted'], check: () => undefined, touches,
  resolve: (_file, input) => Rows.parse(input), apply: (file, rows) => { file.add(-rows.rows.length); return undoWith(restoreRows, rows) }, example: { rows: ['r_1'] },
})
const restoreNothing: Inverse<Reader, Writer, 'restoreNothing', z.infer<typeof Nothing>> = defineInverse<Reader, Writer>()({ name: 'restoreNothing', version: 1, stored: Nothing, refuses: [], check: () => undefined, touches, apply: () => undoWith(restoreNothing, {}) })
const recalculate = defineEdit<Reader, Writer>()({
  name: 'recalculate', version: 1, role: 'editor', says: 'Works everything out again', input: z.strictObject({}), stored: Nothing, refuses: [], check: () => undefined, touches,
  resolve: () => ({}), apply: () => undoWith(restoreNothing, {}), example: {},
})
const changing = (value: unknown, to: object) => () => { if (typeof value !== 'object' || value === null) throw new Error('There is nothing to change'); Object.assign(value, to) }

describe('what defines an edit, an action and a type', () => {
  it('K03 offers nobody a way to carry out a stored edit without its check', () => {
    expect(Object.keys(offered).filter((name) => /replay|step/i.test(name))).toEqual([])
    const file = counter(1), ready = deleteRows.confirm(file, { rows: 'all' })
    expect(isRefusal(ready)).toBe(true)
    expect(file.count).toBe(1)
  })
  it('K04 lets nobody give an undo, an edit or a refusal another name', () => {
    const file = counter(1), undo = undoWith(deleteRows, Rows.parse({ rows: ['r_1'] })), ready = deleteRows.confirm(file, { rows: ['r_1'] })
    expect(changing(undo, { edit: 'restoreRows' })).toThrow(TypeError)
    expect(changing(undo, { recorded: { rows: [] } })).toThrow(TypeError)
    expect(() => Object.defineProperty(undo, 'edit', { value: 'restoreRows' })).toThrow(TypeError)
    expect(() => { Object.setPrototypeOf(undo, { edit: 'restoreRows' }) }).toThrow(TypeError)
    expect(changing(undo.recorded, { rows: [] })).toThrow(TypeError)
    expect([undo.edit, undo.version, undo.recorded]).toEqual(['deleteRows', 1, { rows: ['r_1'] }])
    if (isRefusal(ready)) throw new Error(ready.message)
    expect(changing(ready, { edit: 'restoreRows' })).toThrow(TypeError)
    expect(changing(ready.touches, [{ writes: 'other' }])).toThrow(TypeError)
    expect(changing(deleteRows, { name: 'restoreRows' })).toThrow(TypeError)
  })
  it('K40 fixes every definition all the way down when it is made', () => {
    const role = { history: 'editor' } as const, action = reads({ role: 'viewer', does: 'Reads', roles: { ...role }, input: z.strictObject({ id: z.string(), parts: z.union([z.object({ of: z.enum(['a', 'b']) }), z.string()]) }), reply: z.looseObject({ list: z.array(z.object({ at: z.string() })) }) })
    expect(changing(action, { kind: 'writes' })).toThrow(TypeError)
    expect(changing(action.roles, { history: 'viewer' })).toThrow(TypeError)
    expect(changing(action.input.shape, { id: z.unknown() })).toThrow(TypeError)
    expect(changing(action.reply.shape.list.element.shape, { at: z.unknown() })).toThrow(TypeError)
    expect(changing(action.input.shape.parts.options, [z.unknown()])).toThrow(TypeError)
    const type = defineType<Reader, Writer>()({ name: 'rows', edits: [deleteRows, recalculate], inverses: [restoreRows], empty: () => new Uint8Array(), open: () => counter(0), save: () => new Uint8Array(), overlaps: () => true, settle: () => undefined, putResults: () => undefined })
    expect(changing(type, { name: 'others' })).toThrow(TypeError)
    expect(changing(type.edits, [recalculate])).toThrow(TypeError)
    for (const part of [deleteRows.refuses, deleteRows.example, type.inverses]) expect(changing(part, [restoreRows])).toThrow(TypeError)
    expect(deleteRows.input.safeParse({ rows: ['r_1'] }).success).toBe(true)
    for (const action2 of Object.values(offered.actions)) expect([Object.isFrozen(action2), Object.isFrozen(action2.input.shape), Object.isFrozen(action2.reply.shape), 'roles' in action2 ? Object.isFrozen(action2.roles) : true]).toEqual([true, true, true, true])
  })
  it('K38 accepts an edit that needs no fields', () => {
    const file = counter(1), ready = recalculate.prepare(file, {}, { ids: { next: () => 'x1' }, author: 'u_1', now: '2026-12-19T00:00:00.000Z', linked: () => undefined, upload: () => undefined })
    if (isRefusal(ready)) throw new Error(ready.message)
    expect([ready.edit, ready.recorded]).toEqual(['recalculate', {}])
    expect(isRefusal(ready.run(file))).toBe(false)
    type Refuses<T> = unknown extends MustBeRecordable<T> ? false : true
    const refuses: readonly [Refuses<z.infer<typeof Nothing>>, Refuses<{ readonly name: string }>, Refuses<Readonly<Record<string, boolean>>>] = [false, true, true]
    expect(refuses).toEqual([false, true, true])
  })
  it('K35 takes nothing that could be changed later as the state of a file or as a recorded edit', () => {
    type Refuses<T> = unknown extends MustBeReadonly<T> ? false : true
    const one = { cache: z.record(z.string(), z.number()), bytes: z.instanceof(Uint8Array), at: z.date(), all: z.array(z.strictObject({ one: z.array(z.number()) }).readonly()).readonly(), seen: z.map(z.string(), z.set(z.string())).readonly(), inside: z.strictObject({ two: z.number() }) } as const
    type In<K extends keyof typeof one> = { readonly [P in K]: z.infer<(typeof one)[P]> }
    const loose: readonly [Refuses<In<'cache'>>, Refuses<In<'bytes'>>, Refuses<In<'at'>>, Refuses<In<'all'>>, Refuses<In<'seen'>>, Refuses<In<'inside'>>] = [true, true, true, true, true, true]
    const fine: readonly [Refuses<{ readonly cache: Readonly<Record<string, number>> }>, Refuses<{ readonly all: ReadonlyMap<string, readonly number[]> }>, unknown extends MustBeRecordable<Rows> ? false : true] = [false, false, false]
    expect([...loose, ...fine]).toEqual([true, true, true, true, true, true, false, false, false])
  })
})
describe('reading an ID', () => {
  for (const text of ['r_1', 'r_a0Z', 'r_', 'r_a-b', 'r_1\n', ' r_1', 'x_1', 'R_1', '', 'r_é', 'r_1 r_2']) it(`F12 takes ${JSON.stringify(text)} exactly when the schema takes it`, () => {
    const read = RowId.safeParse(text)
    expect(idIn(RowId, 'r_', text)).toBe(read.success ? read.data : undefined)
  })
})
