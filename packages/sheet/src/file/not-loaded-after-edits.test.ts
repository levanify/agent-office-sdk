import { isRefusal, type RawEdit, type Recorded, type Refusal } from '@office/core'
import { expect, it } from 'vitest'
import { atNine, contextOf, done, fromFile, openSheet, type OpenSheet } from '../changing/on-the-rich-workbook.ts'
import { cellAt, formulaAt, madeFile, opened, rewritten, valueAt, written } from './made-file.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { leaveAsOffice, type Left } from './office-file.ts'
import { readOds } from './read-ods.ts'
import { readXls } from './read-xls.ts'
import { readXlsb } from './read-xlsb.ts'
import { openSnapshot, saveSnapshot } from './snapshot.ts'
import { leaveAsOds } from './write-ods.ts'
import { leaveAsXls } from './write-xls.ts'
import { leaveAsXlsb } from './write-xlsb.ts'

const formula = 'A1-(-4,3)',
  numbers =
    '<row r="1"><c r="A1"><v>5</v></c><c r="B1"><v>0.2</v></c><c r="C1"><f>A1+1</f><v>6</v></c><c r="D1"><f>B1*10</f><v>2</v></c></row>'
let count = 0
const asked = (file: OpenSheet, edit: RawEdit): Recorded =>
  done(file.request([edit], contextOf('u_1', `k${++count}x`), atNine))
const undone = (file: OpenSheet, { undo, resultsBefore }: Recorded): Recorded =>
  done(file.accept(undo, atNine, {}, 'undo', [resultsBefore]))
function withChart(): OpenSheet {
  const file = fromFile({ sheets: [{ rows: numbers }] })
  asked(file, {
    edit: 'addChart',
    on: 'Sheet1!H2',
    name: 'Chart 1',
    kind: 'column',
    data: { range: 'Sheet1!A1:D1' },
  })
  return file
}
const refused = (bytes: Uint8Array): Uint8Array =>
  rewritten(bytes, (text) => text.replace(/(<c r="B1"[^>]*>)<v>0\.2<\/v>/, `$1<f>${formula}</f><v>0.2</v>`))
const uploaded = (): OpenSheet => openSheet(saveSnapshot(opened(refused(written(withChart().reader).bytes))))
const fromRows = (rows: string): OpenSheet => openSheet(saveSnapshot(opened(refused(madeFile({ sheets: [{ rows }] })))))
function taken(left: Left | Refusal): Left {
  if (isRefusal(left)) throw new Error(left.message)
  return left
}
interface Copied {
  readonly format: string
  readonly book: Workbook
  readonly notes?: readonly string[] | undefined
}
function copiesOf({ reader }: OpenSheet): readonly Copied[] {
  const xlsx = taken(leaveAsOffice(reader, 'full', '2026-12-19T00:00:00Z')),
    xlsb = taken(leaveAsXlsb(reader, 'full')),
    xls = taken(leaveAsXls(reader, 'full')),
    ods = taken(leaveAsOds(reader, 'full'))
  return [
    { format: 'XLSX', book: opened(xlsx.bytes), notes: xlsx.notes },
    { format: 'XLSB', book: readXlsb(xlsb.bytes, 'Book').book, notes: xlsb.notes },
    { format: 'XLS', book: readXls(xls.bytes, 'Book').book, notes: xls.notes },
    { format: 'ODS', book: readOds(ods.bytes, 'Book').book, notes: ods.notes },
  ]
}
const inCopies = (file: OpenSheet, row = 1): readonly unknown[] =>
  copiesOf(file).map(({ format, book, notes = [] }) => ({
    format,
    kept: valueAt(book, `B${row}`),
    formula: formulaAt(book, `B${row}`),
    readsIt: valueAt(book, `D${row}`),
    told: notes.some(
      (note) => note.includes(`in Sheet1!B${row},`) && note.endsWith('This copy holds the last values instead.'),
    ),
  }))
const everyCopy = ['XLSX', 'XLSB', 'XLS', 'ODS'].map((format) => ({
  format,
  kept: 0.2,
  formula: undefined,
  readsIt: 2,
  told: true,
}))
const edits: readonly (readonly [string, RawEdit, number])[] = [
  ['a number in an unrelated cell', { edit: 'setCells', at: 'Sheet1!Z99', values: [[1]] }, 1],
  ['a chart title', { edit: 'setChartText', chart: 'Sheet1!Chart 1', title: 'Growth' }, 1],
  ['a row inserted above', { edit: 'insertRows', before: 'Sheet1!1', count: 1 }, 2],
  ['a new sheet', { edit: 'addSheet', name: 'More' }, 1],
  ['a new name', { edit: 'setName', name: 'Rate', means: '=Sheet1!$C$1' }, 1],
]
it('F05 starts with the number from the file for a formula that Excel cannot load [cap:SH-73]', () => {
  const file = uploaded()
  expect(formulaAt(openSnapshot(file.save()), 'B1')).toBe(formula)
  expect(inCopies(file)).toEqual(everyCopy)
})
it.each(edits)(
  'F05 keeps the number of a formula that Excel cannot load, and of the cell that reads it, after %s and its undo',
  (_name, edit, row) => {
    const file = uploaded(),
      change = asked(file, edit)
    expect(inCopies(file, row)).toEqual(everyCopy)
    const again = openSheet(file.save())
    expect(inCopies(again, row)).toEqual(everyCopy)
    asked(again, { edit: 'setCells', at: 'Sheet1!Z120', values: [[7]] })
    expect(inCopies(again, row)).toEqual(everyCopy)
    undone(file, change)
    expect(inCopies(file)).toEqual(everyCopy)
    expect(formulaAt(openSnapshot(file.save()), 'B1')).toBe(formula)
  },
)
it('F05 keeps such a number in a copy that nobody edited when another cell has a different saved number [cap:SH-73]', () => {
  const file = fromRows(numbers.replace('<v>6</v>', '<v>99</v>'))
  expect(inCopies(file)).toEqual(everyCopy)
  asked(file, { edit: 'setCells', at: 'Sheet1!Z99', values: [[1]] })
  expect(inCopies(file)).toEqual(everyCopy)
  expect(copiesOf(file).map(({ book }) => valueAt(book, 'C1'))).toEqual([6, 6, 6, 6])
})
it('F05 keeps every number of an array formula that Excel cannot load, before and after an edit and its undo [cap:SH-73]', () => {
  const file = fromRows(
      [0.2, 0.3, 0.4]
        .map((saved, i) => {
          const held = i === 0 ? '<f t="array" ref="B1:B3">A1:A3-(-4,3)</f>' : ''
          return `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c><c r="B${i + 1}">${held}<v>${saved}</v></c></row>`
        })
        .join(''),
    ),
    numbersIn = (): readonly unknown[] =>
      copiesOf(file).map(({ book }) => ['B1', 'B2', 'B3'].map((at) => valueAt(book, at))),
    saved = Array.from({ length: 4 }, () => [0.2, 0.3, 0.4])
  expect(numbersIn()).toEqual(saved)
  const change = asked(file, { edit: 'setCells', at: 'Sheet1!Z99', values: [[1]] })
  expect(numbersIn()).toEqual(saved)
  undone(file, change)
  expect(numbersIn()).toEqual(saved)
})
it('F05 marks the number of such a formula as old when a cell that it reads changes, and takes it back with undo [cap:SH-73]', () => {
  const file = uploaded(),
    change = asked(file, { edit: 'setCells', at: 'Sheet1!A1', values: [[9]] }),
    old = { state: 'out_of_date', lastKnown: 0.2 }
  expect(cellAt(openSnapshot(file.save()), 'B1')?.result).toEqual(old)
  const copy = written(file.reader)
  expect(copy.notCurrent.find(({ place }) => place === 'Sheet1!B1')).toMatchObject({
    state: 'out_of_date',
    lastKnown: 0.2,
    noted: true,
  })
  expect(valueAt(opened(copy.bytes), 'B1')).toEqual({ error: '#N/A' })
  expect(copy.notes?.filter((note) => note.endsWith('This copy holds the last values instead.')) ?? []).toEqual([])
  const again = openSheet(file.save())
  asked(again, { edit: 'insertRows', before: 'Sheet1!1', count: 1 })
  expect(cellAt(openSnapshot(again.save()), 'B2')?.result).toEqual(old)
  undone(file, change)
  expect(inCopies(file)).toEqual(everyCopy)
})
it('F05 calculates such a formula as before when somebody types it here, also after opening again [cap:SH-73]', () => {
  const file = withChart(),
    calculated = { state: 'calculated', value: { error: '#VALUE!' } }
  asked(file, { edit: 'setCells', at: 'Sheet1!B1', values: [[`=${formula}`]] })
  expect(cellAt(openSnapshot(file.save()), 'B1')?.result).toEqual(calculated)
  const again = openSheet(file.save())
  asked(again, { edit: 'setCells', at: 'Sheet1!A1', values: [[9]] })
  asked(again, { edit: 'insertRows', before: 'Sheet1!1', count: 1 })
  expect(cellAt(openSnapshot(again.save()), 'B2')?.result).toEqual(calculated)
})
