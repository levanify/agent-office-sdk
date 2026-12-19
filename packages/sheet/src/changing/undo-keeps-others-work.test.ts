import type { RawEdit } from '@office/core'
import { describe, expect, it } from 'vitest'
import { everyEdit } from './every-edit.data.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'
import { randomFrom } from './random-edits.ts'
import { plainView, structured, structureEdit } from './structure-edits.ts'

const rich = calculated(), chains = 8, long = 25
function takenBack(bytes: Uint8Array, mine: RawEdit, theirs: RawEdit): 'asked' | 'kept' | 'lost' | 'refused' {
  const file = openSheet(bytes), first = file.request([mine], contextOf('u_1', 'ax'), atNine)
  if ('refusal' in first) return 'refused'
  const second = file.request([theirs], contextOf('u_2', 'bx'), atNine)
  if ('refusal' in second) return 'refused'
  const before = openSheet(file.save()), back = file.accept(first.undo, atNine, {}, 'undo', [first.resultsBefore])
  if ('refusal' in back || before.clashes(back.touched, second.touched)) return 'asked'
  const alone = openSheet(bytes), again = alone.accept(second.edits, atNine)
  return 'refusal' in again ? (/^insert(?:Rows|Columns)$/.test(theirs.edit) ? 'kept' : 'lost') : JSON.stringify(plainView(alone.reader, 'both orders')) !== JSON.stringify(plainView(file.reader, 'both orders')) ? 'lost' : 'kept'
}
const made: readonly (readonly [string, RawEdit, RawEdit])[] = [
  ['rows, a number', { edit: 'insertRows', before: 'Revenue!3', count: 2 }, { edit: 'setCells', at: 'Revenue!B4', values: [[5]] }],
  ['rows, a colour', { edit: 'insertRows', before: 'Revenue!3', count: 2 }, { edit: 'setStyle', range: 'Revenue!B4', fill: '#FFEE00' }],
  ['rows, a comment', { edit: 'insertRows', before: 'Revenue!3', count: 2 }, { edit: 'addComment', at: 'Revenue!B4', text: 'Why?' }],
  ['rows, a note', { edit: 'insertRows', before: 'Revenue!3', count: 2 }, { edit: 'setNote', cell: 'Revenue!B4', text: 'New' }],
  ['rows, a formula that reads them', { edit: 'insertRows', before: 'Revenue!3', count: 2 }, { edit: 'setCells', at: 'Deals!J1', values: [['=SUM(Revenue!B3:B4)']] }],
  ['rows, a name', { edit: 'insertRows', before: 'Revenue!3', count: 2 }, { edit: 'setName', name: 'Added', means: 'Revenue!B3:B4' }],
  ['rows, a source', { edit: 'insertRows', before: 'Revenue!3', count: 2 }, { edit: 'citeSource', at: 'Revenue!B4', note: 'Ours' }],
  ['rows, a height', { edit: 'insertRows', before: 'Revenue!3', count: 2 }, { edit: 'setSize', rows: 'Revenue!4:4', size: 40 }],
  ['columns, a number', { edit: 'insertColumns', before: 'Revenue!C', count: 1 }, { edit: 'setCells', at: 'Revenue!C5', values: [['x']] }],
  ['a sheet, a number', { edit: 'addSheet', name: 'Plan' }, { edit: 'setCells', at: 'Plan!A1', values: [[1]] }],
  ['a sheet, a formula that reads it', { edit: 'addSheet', name: 'Plan' }, { edit: 'setCells', at: 'Deals!J1', values: [['=Plan!A1']] }],
  ['a sheet, its name', { edit: 'addSheet', name: 'Plan' }, { edit: 'renameSheet', sheet: 'Plan', name: 'Budget' }],
  ['a sheet, its page', { edit: 'addSheet', name: 'Plan' }, { edit: 'setSheetView', sheet: 'Plan', gridLines: false }],
  ['a copied sheet, a number', { edit: 'copySheet', sheet: 'Deals', name: 'Plan' }, { edit: 'setCells', at: 'Plan!B2', values: [[1]] }],
  ['a table, its name', { edit: 'setTable', name: 'Plan', range: 'Revenue!J20:K22' }, { edit: 'setTable', table: 'Plan', name: 'Budget' }],
  ['a table, a heading', { edit: 'setTable', name: 'Plan', range: 'Revenue!J20:K22' }, { edit: 'setCells', at: 'Revenue!J20', values: [['Owner']] }],
  ['a table, a filter', { edit: 'setTable', name: 'Plan', range: 'Revenue!J20:K22' }, { edit: 'setFilter', range: 'Plan', columns: [] }],
  ['a table, a total', { edit: 'setTable', name: 'Plan', range: 'Revenue!J20:K22' }, { edit: 'setTable', table: 'Plan', totals: { Column1: 'sum' } }],
  ['a table, a row under it', { edit: 'setTable', name: 'Plan', range: 'Revenue!J20:K22' }, { edit: 'setCells', at: 'Revenue!J23', values: [['Ann']] }],
  ['a table, a formula that names it', { edit: 'setTable', name: 'Plan', range: 'Revenue!J20:K22' }, { edit: 'setCells', at: 'Deals!J1', values: [['=ROWS(Plan)']] }],
  ['a new name of a table, a formula with it', { edit: 'setTable', table: 'Deals', name: 'Plan' }, { edit: 'setCells', at: 'Deals!J1', values: [['=ROWS(Plan)']] }],
  ['a new heading, a formula with it', { edit: 'setCells', at: 'Deals!B1', values: [['Cost']] }, { edit: 'setCells', at: 'Deals!J1', values: [['=SUM(Deals[Cost])']] }],
  ['a name, a formula with it', { edit: 'setName', name: 'Plan', means: 'Revenue!B3' }, { edit: 'setCells', at: 'Deals!J1', values: [['=Plan*2']] }],
  ['a name, its meaning', { edit: 'setName', name: 'Plan', means: 'Revenue!B3' }, { edit: 'setName', name: 'Plan', means: 'Revenue!B4' }],
  ['a note, its words', { edit: 'setNote', cell: 'Revenue!J3', text: 'Mine' }, { edit: 'setNote', cell: 'Revenue!J3', text: 'Theirs' }],
  ['a rule, another in its place', { edit: 'setInputRule', range: 'Revenue!J3', rule: { allow: 'list', from: '1,2' } }, { edit: 'setInputRule', range: 'Revenue!J3', rule: { allow: 'list', from: '3,4' } }],
  ['a merge, words in it', { edit: 'mergeCells', range: 'Revenue!J3:K4', how: 'merge' }, { edit: 'setCells', at: 'Revenue!J3', values: [['Theirs']] }],
]

describe('what another person did with something new is not lost when it is taken back', () => {
  it.each(made)('A10 E03 asks before taking back %s', (_says, mine, theirs) => { expect(takenBack(rich, mine, theirs)).toBe('asked') })
  it.each<readonly [string, RawEdit]>([
    ['its title', { edit: 'setChartText', title: 'Theirs' }], ['its data', { edit: 'setChartData', data: { range: 'Revenue!A2:B5' } }], ['one more series', { edit: 'addSeries', data: { series: [{ name: 'Mine', values: [1, 2, 3, 4] }] } }],
    ['an axis', { edit: 'setAxis', axis: 'values', least: 0 }], ['its colours', { edit: 'setChartStyle', colours: ['#FF0000'] }], ['a copy of it', { edit: 'copyChart', to: 'Deals!H20' }],
    ['its place', { edit: 'placeOnSheet', at: 'Revenue!N40' }], ['a comment on it', { edit: 'addComment', text: 'Why?' }],
  ])('A10 E03 G01 asks before taking back a new chart when another person changed %s', (says, theirs) => {
    const file = openSheet(rich), first = done(file.request([{ edit: 'addChart', on: 'Revenue!H30', kind: 'column', data: { range: 'Revenue!A2:C5' } }], contextOf('u_1', 'ax'), atNine))
    const chart = `Revenue!${String(file.reader.sheets.find((sheet) => sheet.name === 'Revenue')?.parts.drawings.at(-1)?.name)}`, aim = theirs.edit === 'placeOnSheet' ? { shape: chart } : theirs.edit === 'addComment' ? { at: chart } : { chart }
    const second = done(file.request([{ ...theirs, ...aim }], contextOf('u_2', 'bx'), atNine)), before = openSheet(file.save()), back = file.accept(first.undo, atNine, {}, 'undo', [first.resultsBefore])
    expect([says, 'refusal' in back || before.clashes(back.touched, second.touched)]).toEqual([says, true])
  })
  it('A10 E03 asks before taking back a comment that has an answer or was closed', () => {
    for (const theirs of [{ edit: 'replyToComment', text: 'Yes' }, { edit: 'resolveComment', open: false }]) {
      const file = openSheet(rich), first = done(file.request([{ edit: 'addComment', at: 'Revenue!B3', text: 'Why?' }], contextOf('u_1', 'ax'), atNine)), comment = file.reader.margin.comments.at(-1)?.id, second = done(file.request([{ ...theirs, comment }], contextOf('u_2', 'bx'), atNine)), before = openSheet(file.save())
      expect([theirs.edit, before.clashes(done(file.accept(first.undo, atNine, {}, 'undo')).touched, second.touched)]).toEqual([theirs.edit, true])
    }
  })
  it('A10 S26 an older text of a comment comes back where its cell is now', () => {
    const file = openSheet(rich), [comment] = file.reader.margin.comments, first = done(file.request([{ edit: 'editComment', comment: comment?.id, text: 'Really?' }], contextOf('u_1', 'ax'), atNine))
    done(file.request([{ edit: 'moveCells', from: 'Revenue!B3:C4', to: 'Revenue!J3' }], contextOf('u_2', 'bx'), atNine))
    const where = file.reader.margin.comments.map((c) => file.reader.addressOf(c.at))
    done(file.accept(first.undo, atNine, {}, 'undo'))
    expect([file.reader.margin.comments[0]?.text, file.reader.margin.comments.map((c) => file.reader.addressOf(c.at))]).toEqual([comment?.text, where])
  })
  it.each<readonly [string, RawEdit, RawEdit]>([
    ['a link of a row that is gone', { edit: 'setHyperlink', at: 'Revenue!A8', to: null }, { edit: 'deleteRows', rows: 'Revenue!8:9' }],
    ['a heading of a table that has a new column', { edit: 'setCells', at: 'Deals!D1', values: [['Cost']] }, { edit: 'insertColumns', before: 'Deals!B', count: 1 }],
    ['a column whose formulas read moved cells', { edit: 'deleteColumns', columns: 'Revenue!D:D' }, { edit: 'moveCells', from: 'Revenue!B3:C4', to: 'Revenue!J3' }],
    ['a column of a table that has a new row', { edit: 'deleteColumns', columns: 'Deals!B:B' }, { edit: 'insertRows', before: 'Deals!3', count: 1 }],
    ['the order of sheets after the next one went', { edit: 'moveSheet', sheet: 'Model', position: 1 }, { edit: 'deleteSheet', sheet: 'Deals' }],
  ])('A10 E03 asks before taking back %s', (_says, mine, theirs) => { expect(takenBack(rich, mine, theirs)).toBe('asked') })
  it('A10 takes back without asking while the other person worked elsewhere', () => {
    for (const [, mine] of made) expect([mine, takenBack(rich, mine, { edit: 'setCells', at: 'Model!J30', values: [['x']] })]).toEqual([mine, 'kept'])
  })
  for (let seed = 1; seed <= chains; seed++) it(`A10 E03 loses nothing after any two edits (${seed} of ${chains})`, () => {
    const random = randomFrom(seed * 3_301), file = openSheet(structured().save())
    for (let tries = 0; tries < long; tries++) {
      const bytes = file.save(), mine = structureEdit(random, file.reader)
      if ('refusal' in file.request([mine], contextOf('u_1', `s${tries}x`), atNine)) continue
      const theirs = structureEdit(random, file.reader)
      if (theirs.edit !== 'copySheet') expect([takenBack(bytes, mine, theirs), mine, theirs]).not.toEqual(['lost', mine, theirs])
    }
  })
  it.each(everyEdit.filter(({ edit }) => edit !== 'copySheet'))('A10 E03 loses nothing that $edit made after another edit', ({ edit, inputs }) => {
    const [input] = inputs, theirs = { ...input, edit }
    for (const [, mine] of made) expect([takenBack(rich, mine, theirs), mine, theirs]).not.toEqual(['lost', mine, theirs])
  })
})
