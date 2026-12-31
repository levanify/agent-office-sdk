import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { ChangeId, LocalCopy, RequestId, Revision, type Change, type RawEdit, type Recorded } from '@office/core'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import { formulaAt, valueAt } from '../file/made-file.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { sheet } from '../public.ts'
import { atNine, contextOf, done, fromFile, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'

const line = (row: number, name: number, n: number): string =>
  `<row r="${row}"><c r="A${row}"><v>${name}</v></c><c r="B${row}"><v>${n}</v></c></row>`
const start = fromFile({
  sheets: [
    {
      name: 'S',
      rows: `${line(1, 1, 10)}${line(2, 2, 20)}${line(3, 3, 30)}<row r="4"><c r="B4"><f>SUM(B1:B3)</f><v>60</v></c></row>`,
    },
  ],
}).save()
class Office {
  readonly file: OpenSheet = openSheet(start)
  readonly mine = new LocalCopy<WorkbookReader, Workbook>(sheet, start, 0)
  #revision = 0
  #made = 0
  readonly types = (...edits: readonly RawEdit[]): void => {
    const made = this.mine.edit(
      edits,
      contextOf('u_1', `n${this.#made}x`),
      `c${this.#made++}`,
      edits.map((e) => e.edit).join(' '),
    )
    if ('refusal' in made) throw new Error(made.refusal.message)
  }
  readonly saved = (recorded: Recorded, changeId: string): Change => ({
    id: Schema.decodeUnknownSync(ChangeId)(`h_${++this.#revision}`),
    revision: Schema.decodeUnknownSync(Revision)(this.#revision),
    changeId,
    by: 'u',
    byName: 'U',
    via: 'web',
    session: 's',
    at: atNine.now,
    requestId: Schema.decodeUnknownSync(RequestId)('q_1'),
    undoes: [],
    says: '',
    recorded,
  })
  readonly others = (...edits: readonly RawEdit[]): Change =>
    this.saved(done(this.file.request(edits, contextOf('u_2', 'o'), atNine)), 'other')
  readonly see = (): readonly unknown[] =>
    ['A1', 'B1', 'A2', 'B2', 'A3', 'B3', 'A4', 'B4', 'A5', 'B5'].map((at) =>
      valueAt(openSnapshot(saveSnapshot(this.mine.reader)), at),
    )
  readonly formula = (at: string): unknown => formulaAt(openSnapshot(saveSnapshot(this.mine.reader)), at)
}
const row = { edit: 'insertRows', before: 'S!3', count: 1 },
  inRow = { edit: 'setCells', at: 'S!A3', values: [[9, 5]] },
  apart = { edit: 'setCells', at: 'S!B1', values: [[11]] }

describe('edits that wait for the answer to an earlier one', () => {
  it('E16 takes back what was typed into a row that was refused, keeps the edit beside it, and the server agrees', () => {
    const office = new Office(),
      { mine, file } = office
    office.types(row)
    office.types(inRow)
    office.types(apart)
    expect(office.see().slice(0, 8)).toEqual([1, 11, 2, 20, 9, 5, 3, 30])
    const [first, second, third] = mine.waiting
    if (first === undefined || second === undefined || third === undefined) throw new Error('Nothing waits')
    const lost = mine.refused(first.turn, { refused: 'locked', message: 'Somebody is typing here' })
    expect(lost.map((l) => [l.says, l.reason])).toEqual([
      ['insertRows', 'locked'],
      ['setCells', 'deleted'],
    ])
    expect(mine.waiting.map((w) => w.changeId)).toEqual([third.changeId])
    expect(office.see().slice(0, 6)).toEqual([1, 11, 2, 20, 3, 30])
    expect(file.accept(second.recorded.edits, atNine)).toMatchObject({ refusal: { refused: 'deleted' } })
    expect(mine.refused(second.turn, { refused: 'deleted', message: 'It is gone' })).toEqual([])
    expect(mine.take(office.saved(done(file.accept(third.recorded.edits, atNine)), third.changeId))).toEqual([])
    expect(office.see().slice(0, 8)).toEqual([1, 11, 2, 20, 3, 30, null, 61])
    expect(mine.waiting).toEqual([])
  })
  it('E16 does the refused ones again in their order, also after somebody else changed the file', () => {
    const office = new Office(),
      { mine, file } = office
    office.types(row)
    office.types(inRow)
    const [first] = mine.waiting,
      lost = mine.refused(first?.turn ?? 0, { refused: 'locked', message: 'Somebody is typing here' })
    mine.take(office.others({ edit: 'deleteRows', rows: 'S!1:1' }))
    const [inserted, typed] = lost
    if (inserted === undefined || typed === undefined) throw new Error('Nothing came back')
    expect(mine.again(typed.edits, 'too early', '')).toMatchObject({ refusal: { refused: 'deleted' } })
    for (const [i, { edits, says }] of lost.entries())
      expect(mine.again(edits, `again ${i}`, says)).not.toHaveProperty('refusal')
    for (const waiting of mine.waiting)
      expect(mine.take(office.saved(done(file.accept(waiting.recorded.edits, atNine)), waiting.changeId))).toEqual([])
    expect(office.see().slice(0, 8)).toEqual([2, 20, 9, 5, 3, 30, null, 55])
    expect(valueAt(openSnapshot(file.save()), 'B4')).toBe(55)
  })
  it('E16 gives back a formula that reads a refused row, and does not let it read another one', () => {
    const office = new Office(),
      { mine } = office
    office.types(row)
    office.types(inRow)
    office.types({ edit: 'setCells', at: 'S!D1', values: [['=B3*2']] })
    expect(office.formula('D1')).toBe('B3*2')
    const [first] = mine.waiting,
      lost = mine.refused(first?.turn ?? 0, { refused: 'locked', message: 'Somebody is typing here' })
    expect(lost.map((l) => l.changeId).slice(0, 2)).toEqual(['c0', 'c1'])
    expect([undefined, '#REF!*2']).toContain(office.formula('D1'))
  })
})
