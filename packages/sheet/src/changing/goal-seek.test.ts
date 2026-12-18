import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { openSnapshot } from '../file/snapshot.ts'
import { valueAt } from '../file/made-file.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'

type Asked = Readonly<Record<string, unknown>> & { readonly edit: string }
const start = calculated(writtenWorkbook({ sheets: { Plan: { A1: 100, A2: 0.5, A3: '=A1*A2', B1: 1, B2: 2 } } }))
const seek = { edit: 'goalSeek', result: 'Plan!A3', wanted: 80, input: 'Plan!A2' }, chart = { edit: 'addChart', on: 'Plan!D4', kind: 'column', data: { series: [{ name: 'One', values: 'Plan!B1:B2' }] } }, number = { edit: 'setCells', at: 'Plan!B1', values: [[7]] }
const ask = (file: OpenSheet, ...edits: readonly Asked[]): ReturnType<OpenSheet['request']> => file.request(edits, contextOf(), atNine)

it.each<readonly [string, (file: OpenSheet) => void]>([
  ['a chart was taken back', (file) => { file.takeBack(done(ask(file, chart))) }],
  ['a number was taken back', (file) => { file.takeBack(done(ask(file, number))) }],
  ['a number that nothing uses was taken back and put again', (file) => { const change = done(ask(file, number)); file.takeBack(change); file.replay(change) }],
  ['rows were taken back', (file) => { file.takeBack(done(ask(file, { edit: 'insertRows', before: 'Plan!9', count: 1 }))) }],
  ['a batch was refused at its second edit', (file) => { expect(ask(file, number, { edit: 'removeTable', table: 'None' })).toHaveProperty('refusal') }],
])('N12 an input is found after %s', (_, before) => {
  const file = openSheet(start)
  before(file)
  done(ask(file, seek))
  const book = openSnapshot(file.save())
  expect([valueAt(book, 'Plan!A2'), valueAt(book, 'Plan!A3')]).toEqual([expect.closeTo(0.8, 9), expect.closeTo(80, 6)])
})
it('N12 an input is looked for from what the edits before it in the same batch made', () => {
  const file = openSheet(start)
  done(ask(file, { edit: 'setCells', at: 'Plan!A1', values: [[200]] }, seek))
  const book = openSnapshot(file.save())
  expect([valueAt(book, 'Plan!A2'), valueAt(book, 'Plan!A3')]).toEqual([expect.closeTo(0.4, 9), expect.closeTo(80, 6)])
})
