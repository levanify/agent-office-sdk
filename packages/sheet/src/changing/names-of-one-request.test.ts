import type { RawEdit } from '@office/core'
import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import {
  calculated,
  contextOf,
  atNine,
  done,
  formulas,
  openSheet,
  shown,
  type OpenSheet,
} from './on-the-rich-workbook.ts'
import { everyEdit } from './every-edit.data.ts'
import { stateText } from './state-text.ts'
import { doing, made } from './trying-edits.ts'

const Anything = Schema.Record(Schema.String, Schema.Unknown)
const rich = calculated()
const inOne = (bytes: Uint8Array, edits: readonly RawEdit[]): OpenSheet => {
  const file = openSheet(bytes)
  done(file.request(edits, contextOf(), atNine))
  return file
}
const saying = (
  input: Readonly<Record<string, unknown>>,
  change: (text: string) => string,
): Readonly<Record<string, unknown>> => Schema.decodeUnknownSync(Anything)(JSON.parse(change(JSON.stringify(input))))
const renamed: RawEdit = { edit: 'renameSheet', sheet: 'Revenue', name: 'Takings' }
const outcome = (requests: readonly (readonly RawEdit[])[]): string => {
  const file = openSheet(rich),
    context = contextOf(),
    answers = requests.map((edits) => file.request(edits, context, atNine)),
    refused = answers.find((a) => 'refusal' in a)
  return refused !== undefined && 'refusal' in refused
    ? `${refused.refusal.refused} at ${refused.refusal.message}`
    : stateText(file.reader)
}

describe('the names that a request gives', () => {
  const sheet1 = (): Uint8Array => made({ Sheet1: { A1: 1, A2: 2, B2: 3, B3: 4 } }).save(),
    rename: RawEdit = { edit: 'renameSheet', sheet: 'Sheet1', name: 'New' },
    add: RawEdit = { edit: 'addSheet', name: 'More' }
  for (const name of ['New', 'Sheet1']) {
    it(`S09 S10 a name and a formula may say ${name} after Sheet1 was renamed to New in the same request`, () => {
      const file = inOne(sheet1(), [
        rename,
        add,
        { edit: 'setName', name: 'Two', means: `${name}!B2:B3` },
        { edit: 'setCells', at: `${name}!C1`, values: [[`=SUM(${name}!A1:A2)+SUM(Two)`]] },
        { edit: 'setTable', range: `${name}!E1:F3`, name: 'Plan' },
        { edit: 'setCells', at: `${name}!D1`, values: [[`=SUM(${name}!A1:A2)`]] },
      ])
      expect([shown(file, 'New!C1 New!D1'), formulas(file, 'New!C1')]).toEqual([[10, 3], ['SUM(New!A1:A2)+SUM(Two)']])
    })
  }
  it('S09 an old name that another sheet has now means that other sheet', () => {
    const file = inOne(made({ Jan: { A1: 1 }, Feb: { A1: 2 } }).save(), [
      { edit: 'renameSheet', sheet: 'Jan', name: 'Old' },
      { edit: 'renameSheet', sheet: 'Feb', name: 'Jan' },
      { edit: 'setCells', at: 'Old!B1', values: [['=Jan!A1', '=Old!A1', '=Feb!A1']] },
      { edit: 'setCells', at: 'Jan!C1', values: [[9]] },
      { edit: 'addComment', at: 'Jan!A1', text: 'Why?' },
    ])
    expect([
      shown(file, 'Old!B1 Old!C1 Old!D1 Jan!C1'),
      formulas(file, 'Old!B1 Old!C1 Old!D1'),
      file.reader.margin.comments.map((c) => file.reader.addressOf(c.at)),
    ]).toEqual([[2, 1, 2, 9], ['Jan!A1', 'Old!A1', 'Jan!A1'], ['Jan!A1']])
  })
  it('S09 a name is free again after its sheet was deleted, and a sheet that takes it is meant', () => {
    const file = inOne(made({ Jan: { A1: 1 }, Feb: { A1: 2 } }).save(), [
      { edit: 'deleteSheet', sheet: 'Jan' },
      { edit: 'copySheet', sheet: 'Feb', name: 'Jan' },
      { edit: 'setCells', at: 'Jan!A1', values: [[5]] },
      { edit: 'setCells', at: 'Feb!B1', values: [['=Jan!A1']] },
    ])
    expect(shown(file, 'Feb!B1 Feb!A1')).toEqual([5, 2])
  })
  it('S09 an old name is not known any more to a later request, and a text that names a sheet is not changed', () => {
    const file = inOne(sheet1(), [
        rename,
        { edit: 'setCells', at: 'New!C1', values: [['=INDIRECT("New!A1")', '=IFERROR(INDIRECT("Sheet1!A1"),"gone")']] },
      ]),
      later = file.request([{ edit: 'setCells', at: 'Sheet1!C1', values: [[1]] }], contextOf(), atNine)
    expect([shown(file, 'New!C1 New!D1'), 'refusal' in later ? later.refusal.refused : 'done']).toEqual([
      [1, 'gone'],
      'invalid',
    ])
  })
  it('S11 a table answers to its old and its new name in the request that renames it', () => {
    const deals = { A1: 'Price', A2: 10, A3: 20 },
      file = inOne(doing(made({ S: deals }), { edit: 'setTable', name: 'Deals', range: 'S!A1:A3' }).save(), [
        { edit: 'setTable', table: 'Deals', name: 'Orders' },
        {
          edit: 'setCells',
          at: 'S!D1',
          values: [['=SUM(Deals[Price])', '=SUM(Orders[Price])', '=ROWS(deals)', '=LET(Deals,5,Deals+1)']],
        },
        { edit: 'setTable', table: 'Deals', totals: { Price: 'sum' } },
        { edit: 'setName', name: 'All', means: 'Deals[Price]' },
      ])
    expect([shown(file, 'S!D1 S!E1 S!F1 S!G1 S!A4'), formulas(file, 'S!D1 S!F1 S!G1')]).toEqual([
      [30, 30, 2, 6, 30],
      ['SUM(Orders[Price])', 'ROWS(Orders)', '_xlfn.LET(_xlpm.Deals,5,_xlpm.Deals+1)'],
    ])
  })
  it('S11 a heading answers to its old and its new name in the request that renames it', () => {
    const start = doing(made({ S: { A1: 'Price', A2: 10, B1: 'Units', B2: 3 } }), {
      edit: 'setTable',
      name: 'Deals',
      range: 'S!A1:B2',
    }).save()
    expect(
      shown(
        inOne(start, [
          { edit: 'setCells', at: 'S!A1', values: [['Cost']] },
          {
            edit: 'setCells',
            at: 'S!D1',
            values: [['=SUM(Deals[Price])', '=SUM(Deals[Cost])', '=SUM(Deals[[Price]:[Units]])']],
          },
        ]),
        'S!D1 S!E1 S!F1',
      ),
    ).toEqual([10, 10, 13])
    expect(
      shown(
        inOne(start, [
          { edit: 'setCells', at: 'S!A1', values: [['Units', 'Price']] },
          { edit: 'setCells', at: 'S!D1', values: [['=SUM(Deals[Price])', '=SUM(Deals[Units])']] },
        ]),
        'S!D1 S!E1',
      ),
    ).toEqual([3, 10])
  })
  it('S01 S11 two headings that are typed together may change places, and formulas follow each of them', () => {
    const file = doing(
      made({ S: { A1: 'Price', A2: 10, B1: 'Units', B2: 3 } }),
      { edit: 'setTable', name: 'Deals', range: 'S!A1:B2' },
      { edit: 'setCells', at: 'S!D1', values: [['=SUM(Deals[Price])']] },
      { edit: 'setCells', at: 'S!A1', values: [['Units', 'Price']] },
    )
    expect([shown(file, 'S!A1 S!B1 S!D1'), formulas(file, 'S!D1')]).toEqual([
      ['Units', 'Price', 10],
      ['SUM(Deals[Units])'],
    ])
  })
  it('S11 an old table name that another table has now means that other table', () => {
    const start = doing(
      doing(made({ S: { A1: 'Price', A2: 10, C1: 'Price', C2: 7 } }), {
        edit: 'setTable',
        name: 'One',
        range: 'S!A1:A2',
      }),
      { edit: 'setTable', name: 'Two', range: 'S!C1:C2' },
    ).save()
    expect(
      shown(
        inOne(start, [
          { edit: 'setTable', table: 'One', name: 'Old' },
          { edit: 'setTable', table: 'Two', name: 'One' },
          { edit: 'setCells', at: 'S!F1', values: [['=SUM(One[Price])', '=SUM(Old[Price])', '=SUM(Two[Price])']] },
        ]),
        'S!F1 S!G1 S!H1',
      ),
    ).toEqual([7, 10, 7])
  })
  it.each(everyEdit.filter(({ edit }) => edit !== 'renameSheet'))(
    'S09 A01 $edit may say the new name and the old name of a sheet that the same request renames',
    ({ edit, inputs }) => {
      for (const input of inputs) {
        const next = (name: string): RawEdit => ({
            ...saying(input, (text) => text.replace(/\bRevenue(?=!|")/g, name)),
            edit,
          }),
          apart = outcome([[renamed], [next('Takings')]])
        expect([edit, input, outcome([[renamed, next('Takings')]])]).toEqual([edit, input, apart])
        expect([edit, input, outcome([[renamed, next('Revenue')]]).split(' at ')[0]]).toEqual([
          edit,
          input,
          apart.split(' at ')[0],
        ])
      }
    },
  )
})
