import { describe, expect, it } from 'vitest'
import { cameBack, formulas, openSheet, shown } from '../changing/on-the-rich-workbook.ts'
import { doing } from '../changing/trying-edits.ts'
import { madeFile, opened, rewritten, written } from '../file/made-file.ts'
import { arrive } from '../file/office-file.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { brought } from './trying-uploads.ts'

const plan = (rows: string) => {
  const start = openSheet(saveSnapshot(opened(madeFile({ sheets: [{ name: 'Plan', rows }, { name: 'Costs', rows: '<row r="1"><c r="A1"><v>7</v></c></row>' }] }))))
  start.settle({ now: '2026-12-19T09:00:00', fresh: 'no' })
  const gave = written(start.reader).bytes
  return { start, mine: start.save(), gave }
}
describe('a file that another program than Excel saved', () => {
  it('F11 takes the same value in other words for the same value', () => {
    const { mine, gave } = plan('<row r="1"><c r="A1" t="b"><v>1</v></c><c r="B1" t="e"><v>#N/A</v></c><c r="C1"><v>41129.95763888889</v></c></row>')
    const came = rewritten(gave, (text) => text.replace(/<c r="A1"[^>]*t="b"[^>]*><v>1<\/v>/, '<c r="A1" t="b"><f>TRUE()</f><v>1</v>').replace(/<c r="B1"[^>]*><v>#N\/A<\/v>/, '<c r="B1" t="e"><f>#N/A</f><v>#N/A</v>').replace('41129.95763888889', '41129.9576388889'))
    expect(came).not.toEqual(gave)
    expect(brought(mine, gave, came).told).toEqual({ edits: [], asks: [], twins: [], notes: [] })
  })
  it('F11 keeps its own formula where the file holds one that nobody can read, says so, and can still be edited', () => {
    const { mine, gave } = plan('<row r="1"><c r="A1"><f>SUM(Costs!A1:A3)</f><v>7</v></c><c r="B1"><v>1</v></c></row>')
    const came = rewritten(gave, (text) => text.replace(/<f>SUM\(Costs!A1:A3\)<\/f>/, "<f>SUM('Plan 2:Costs!C3)</f>").replace(/(<c r="B1"[^>]*>)<v>1<\/v>/, '$1<v>2</v>'))
    const { told, after } = brought(mine, gave, came)
    expect([formulas(after, 'Plan!A1'), shown(after, 'Plan!B1'), told.notes]).toEqual([['SUM(Costs!A1:A3)'], [2], ['Some formulas in the file are written in a way that we cannot read. Those cells stay as they were here']])
  })
  it('E03 can be edited although a formula in it cannot be read', () => {
    const { start } = plan(`<row r="1"><c r="A1"><f>SUM('Plan 2:Costs!C3)</f><v>7</v></c><c r="B1"><f>SUM(B2:B3)</f></c></row><row r="2"><c r="B2"><v>1</v></c></row>`)
    doing(start, { edit: 'setCells', at: 'Plan!B3', values: [[4]] })
    expect(shown(start, 'Plan!B1')).toEqual([5])
  })
  it.each([['</sheetData>', ''], ['<sheetData>', ''], ['</row>', ''], ['</c>', ''], ['</worksheet>', ''], ['<row r="1">', '']])('F08 refuses a damaged file that lost %s, and does not read it as an empty one', (from, to) => {
    const { mine, gave } = plan('<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>'), came = rewritten(gave, (text) => text.replace(from, to))
    expect(cameBack({ mine, gave, came, name: 'Book.xlsx', now: '2026-12-19T10:00:00.000Z', ids: { next: () => 'x1' } })).toMatchObject({ refused: 'invalid' })
    expect(arrive(came, 'Book.xlsx')).toMatchObject({ refused: 'invalid' })
  })
  it('F11 leaves a comment of somebody else where it is, and says so', () => {
    const { start } = plan('<row r="1"><c r="A1"><v>1</v></c></row>')
    doing(start, { edit: 'addComment', at: 'Plan!A1', text: 'Why one?' }, { edit: 'addComment', at: 'Plan!B1', text: 'And here?' })
    const gave = written(start.reader).bytes, mine = start.save(), came = rewritten(gave, (text) => text.replace(/<threadedComment [^>]*ref="A1".*?<\/threadedComment>/s, '')), [author] = start.reader.margin.comments.map((c) => c.by)
    const back = (person: string) => { let n = 0; const told = cameBack({ mine, gave, came, name: 'Book.xlsx', now: '2026-12-19T10:00:00.000Z', ids: { next: () => `c${++n}` }, who: { person, isOwner: false } }); return 'refused' in told ? told : [told.edits.map((e) => e.edit), told.notes.length] }
    expect([back(author ?? ''), back('u_else')]).toEqual([[['deleteComment'], 0], [[], 1]])
  })
  it.each(['full', 'numbers'] as const)('F11 changes the rule for colours that was changed, and not another one for the same cells, in a copy that is %s', (copy) => {
    const rule = (priority: number, compare: string, than: number): string => `<conditionalFormatting sqref="A1:A9"><cfRule type="cellIs" priority="${priority}" operator="${compare}"><formula>${than}</formula></cfRule></conditionalFormatting>`
    const start = openSheet(saveSnapshot(opened(madeFile({ sheets: [{ name: 'Plan', rows: '<row r="1"><c r="A1"><v>1</v></c></row>', after: rule(3, 'greaterThan', 50) + rule(1, 'lessThan', 3) + rule(2, 'equal', 9) }] }))))
    const mine = start.save(), gave = written(start.reader, copy).bytes
    expect(brought(mine, gave, rewritten(gave, (text) => text)).told).toEqual({ edits: [], asks: [], twins: [], notes: [] })
    const { after } = brought(mine, gave, rewritten(gave, (text) => text.replace('>50<', '>60<')))
    expect(after.reader.sheets[0]?.parts.formatRules.map((r) => [r.compare, r.priority, r.formulas.map((f) => f.text)])).toEqual([['greaterThan', 3, ['60']], ['lessThan', 1, ['3']], ['equal', 2, ['9']]])
  })
})
