import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { Recorded } from '@office/core'
import {
  atNine,
  contextOf,
  done,
  formulas,
  fromFile,
  openSheet,
  shown,
  type OpenSheet,
} from './on-the-rich-workbook.ts'

const row =
    '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>100</v></c><c r="C1"><v>200</v></c><c r="D1"><f>OFFSET(A1,0,A1)</f><v>100</v></c></row>',
  all = 'A1 B1 C1 D1 E1'
const start = (): OpenSheet => fromFile({ sheets: [{ name: 'S', rows: row }] })
const set = (file: OpenSheet, ...cells: readonly (readonly [string, string | number])[]): Recorded =>
  done(
    file.request(
      cells.map(([at, value]) => ({ edit: 'setCells', at: `S!${at}`, values: [[value]] })),
      contextOf(),
      atNine,
    ),
  )
const asAnOldEngineSaid = (recorded: Recorded, ...cells: readonly (readonly unknown[])[]): Recorded =>
  Schema.decodeUnknownSync(Recorded)({ ...recorded, results: { sheets: [{ sheet: 'w_1', cells }] } })
const before = start().save()
function oldHistory(): Recorded {
  const recorded = set(openSheet(before), ['A1', 2], ['E1', '=MEDIAN(A1:C1)'])
  expect(recorded.results).toEqual({
    sheets: [
      {
        sheet: 'w_1',
        cells: [
          [1, 5, 'c', 100],
          [1, 4, 'c', 200],
        ],
      },
    ],
  })
  return asAnOldEngineSaid(recorded, [1, 5, 'c', 7], [1, 4, 'c', 100])
}

it('E17 shows the numbers that were shown then, after a function was fixed and OFFSET reads another cell', () => {
  const file = openSheet(before),
    history = oldHistory()
  file.replay(history)
  expect(shown(file, all)).toEqual([2, 100, 200, 100, 7])
  const saved = openSheet(file.save())
  expect(shown(saved, all)).toEqual([2, 100, 200, 100, 7])
})
it('E17 says which numbers a new engine works out otherwise, in the first change of today, and can take that back', () => {
  const file = openSheet(before)
  file.replay(oldHistory())
  const saved = openSheet(file.save()),
    today = set(saved, ['G1', 5])
  expect(today).toMatchObject({
    moved: 2,
    resultsBefore: {
      sheets: [
        {
          cells: [
            [1, 4, 'c', 100],
            [1, 5, 'c', 7],
          ],
        },
      ],
    },
  })
  expect(shown(saved, all)).toEqual([2, 100, 200, 200, 100])
  saved.takeBack(today)
  expect(shown(saved, all)).toEqual([2, 100, 200, 100, 7])
})
it('E17 works out again only what an edit of today reaches, and gives the old numbers back when it is undone', () => {
  const file = openSheet(before)
  file.replay(oldHistory())
  const today = set(file, ['C1', 300])
  expect(shown(file, all)).toEqual([2, 100, 300, 300, 100])
  file.takeBack(today)
  expect(shown(file, all)).toEqual([2, 100, 200, 100, 7])
})
it('E17 goes back through an old history to the numbers at its start', () => {
  const file = openSheet(before),
    history = oldHistory()
  file.replay(history)
  file.takeBack(history)
  expect(shown(file, all)).toEqual([1, 100, 200, 100, null])
})
it('E17 opens, recalculates, saves and takes back an old edit whose formula Excel cannot load and nobody can type now [cap:SH-73]', () => {
  const typed = set(openSheet(before), ['E1', '=ABS(C1)']),
    wrong = { error: '#VALUE!' },
    old = asAnOldEngineSaid(
      Schema.decodeUnknownSync(Recorded)(JSON.parse(JSON.stringify(typed).replaceAll('ABS(', 'ROUND('))),
      [1, 5, 'c', wrong],
    )
  expect(
    openSheet(before).request([{ edit: 'setCells', at: 'S!E1', values: [['=ROUND(C1)']] }], contextOf(), atNine),
  ).toHaveProperty('refusal')
  expect(openSheet(before).accept(old.edits, atNine)).not.toHaveProperty('refusal')
  const file = openSheet(before)
  file.replay(old)
  expect([formulas(file, 'S!E1'), shown(file, all)]).toEqual([['ROUND(C1)'], [1, 100, 200, 100, wrong]])
  const saved = openSheet(file.save()),
    today = set(saved, ['C1', 300])
  expect([formulas(saved, 'S!E1'), shown(saved, all)]).toEqual([['ROUND(C1)'], [1, 100, 300, 100, wrong]])
  saved.takeBack(today)
  saved.takeBack(old)
  expect(shown(saved, all)).toEqual([1, 100, 200, 100, null])
})
