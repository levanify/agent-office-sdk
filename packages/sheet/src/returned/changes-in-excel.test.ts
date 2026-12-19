import { describe, expect, it } from 'vitest'
import { calculated, formulas, openSheet, shown, type OpenSheet } from '../changing/on-the-rich-workbook.ts'
import { doing, made } from '../changing/trying-edits.ts'
import { madeFile, opened, partIn, pathsIn, rewritten, written } from '../file/made-file.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { placeAt } from '../read/places.ts'
import { savedByExcel } from './excel-saves.ts'
import { brought, editedInExcel } from './trying-uploads.ts'

const rich = (): OpenSheet => openSheet(calculated()), silent = { edits: [], asks: [], twins: [], notes: [] }
const linksAt = (file: OpenSheet): readonly (string | undefined)[] => file.reader.margin.links.map((l) => file.reader.addressOf(l.at))
describe('A spreadsheet that comes back from Excel', () => {
  it('F11 says nothing changed when Excel only saved the file in its own way', () => { expect(editedInExcel(rich(), []).told).toEqual(silent) })
  it('F11 is written by Excel in another way in this test, or the test proves nothing', () => {
    const before = written(rich().reader).bytes, after = savedByExcel(before)
    expect(pathsIn(after)).not.toEqual(pathsIn(before))
    expect(pathsIn(after).some((p) => partIn(after, p).includes('t="shared"'))).toBe(true)
    expect(partIn(after, 'xl/sharedStrings.xml')).not.toBe(partIn(before, 'xl/sharedStrings.xml'))
    expect(partIn(after, 'xl/styles.xml')).not.toBe(partIn(before, 'xl/styles.xml'))
  })
  it('F11 takes over a typed number and calculates what depends on it', () => {
    const { told, after } = editedInExcel(rich(), [{ edit: 'setCells', at: 'Revenue!B3', values: [[150]] }])
    expect([told.notes, told.asks, told.edits.length]).toEqual([[], [], 1])
    expect(shown(after, 'Revenue!B3 Revenue!B7 Revenue!B12')).toEqual([150, 350, 250])
  })
  it('F11 finds a row again that was renamed, got a new number and was moved down, and flags its link', () => {
    const file = made({ Plan: { A1: 'Line', B1: 'FY26', C1: 'Owner', A2: 'Rent', B2: 10, C2: 'Ann Lee', A3: 'Travel', B3: 20, C3: 'Bo Chen', A4: 'Cloud', B4: 30, C4: 'Cy Diaz', A5: 'Legal', B5: 40, C5: 'Di Evans', A6: 'Total', B6: '=SUM(B2:B5)' } })
    doing(file, { edit: 'linkTo', at: 'Plan!B3', artifact: 'a_1', address: 'Model!C12' })
    const { told, after } = editedInExcel(file, [{ edit: 'insertRows', before: 'Plan!5' }, { edit: 'moveCells', from: 'Plan!A3:C3', to: 'Plan!A5', linksMayGo: true }, { edit: 'deleteRows', rows: 'Plan!3:3' }, { edit: 'setCells', at: 'Plan!A4', values: [['Trips', 12]] }])
    expect(shown(after, 'Plan!A4 Plan!B4 Plan!C4 Plan!B6')).toEqual(['Trips', 12, 'Bo Chen', 92])
    expect(told.asks.map((a) => a.shownAt)).toEqual(['Plan!B3'])
    expect(linksAt(after).every((at) => at === undefined || at === 'Plan!B4')).toBe(true)
  })
  it('F11 keeps a link on its number when its row only moved', () => {
    const file = made({ Plan: { A1: 'Line', B1: 'FY26', A2: 'Rent', B2: 10, A3: 'Travel', B3: 20, A4: 'Cloud', B4: 30, A5: 'Legal', B5: 40 } })
    doing(file, { edit: 'citeSource', at: 'Plan!B2', web: 'https://example.com/' })
    const { told, after } = editedInExcel(file, [{ edit: 'insertRows', before: 'Plan!5' }, { edit: 'moveCells', from: 'Plan!A2:B2', to: 'Plan!A5', linksMayGo: true }, { edit: 'deleteRows', rows: 'Plan!2:2' }])
    expect(told.asks).toEqual([])
    expect(after.reader.margin.sources.map((s) => after.reader.addressOf(s.at))).toEqual(['Plan!B4'])
  })
  it('F11 does not guess between two rows that were the same', () => {
    const file = made({ Plan: { A1: 'Line', B1: 'FY26', A2: 'Other', B2: 5, A3: 'Rent', B3: 10, A4: 'Other', B4: 5, A5: 'Total', B5: '=SUM(B2:B4)' } }), { told } = editedInExcel(file, [{ edit: 'setCells', at: 'Plan!B4', values: [[7]] }])
    const row = (at: string): string => String(placeAt(file.reader, at)), [w] = file.reader.sheets
    expect(w).toBeDefined()
    expect([...told.twins].sort()).toEqual([row('Plan!2:2'), row('Plan!4:4')].sort())
  })
  it('F11 keeps links, sources and comments that were not in the file', () => {
    const { after } = editedInExcel(rich(), [{ edit: 'insertRows', before: 'Revenue!3', count: 2 }, { edit: 'insertColumns', before: 'Revenue!B', count: 1 }]), before = rich().reader
    expect(before.margin.links.map((l) => before.addressOf(l.at))).toEqual(['Revenue!B8'])
    expect(linksAt(after)).toEqual(['Revenue!C10'])
    expect(after.reader.margin.comments.map((c) => [c.id, c.by, after.reader.addressOf(c.at)])).toEqual([['m_1', 'u_1', 'Revenue!D6']])
    expect(after.reader.margin.sources).toHaveLength(before.margin.sources.length)
  })
  it('F11 asks before a number that is linked is typed over', () => {
    const { told, after } = editedInExcel(rich(), [{ edit: 'setCells', at: 'Revenue!B8', values: [[41]], linksMayGo: true }])
    expect(told.asks.map((a) => [a.shownAt, a.why.includes('linked')])).toEqual([['Revenue!B8', true]])
    expect([shown(after, 'Revenue!B8'), after.reader.margin.links]).toEqual([[41], []])
  })
  it('F11 takes over a result that Excel calculated for a formula that we cannot calculate, until a number behind it changes', () => {
    const start = openSheet(saveSnapshot(opened(madeFile({ sheets: [{ name: 'Plan', rows: '<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>CUBEVALUE("x",A1)</f></c><c r="C1"><f>A1*2</f><v>6</v></c></row>' }] }))))
    start.settle({ now: '2026-12-19T09:00:00', fresh: 'no' })
    const mine = start.save(), gave = written(start.reader).bytes, given = opened(gave), [on] = given.sheets
    expect(on).toBeDefined()
    expect(partIn(gave, 'xl/worksheets/sheet1.xml')).toContain('#N/A')
    const { told, after } = brought(mine, gave, savedByExcel(gave, { results: new Map([['B1', '42']]) }))
    expect([told.notes, told.asks]).toEqual([[], []])
    expect([shown(after, 'Plan!B1'), formulas(after, 'Plan!B1')]).toEqual([[42], ['CUBEVALUE("x",A1)']])
    doing(after, { edit: 'setCells', at: 'Plan!A1', values: [[4]] })
    const [sheet] = after.reader.sheets, row = sheet?.rows.keyAt(1), column = sheet?.columns.keyAt(2)
    expect(row === undefined || column === undefined ? undefined : sheet?.cell(row, column)?.result).toEqual({ state: 'out_of_date', lastKnown: 42 })
  })
  it('F11 does not take our own #N/A for a result of Excel', () => {
    const start = openSheet(saveSnapshot(opened(madeFile({ sheets: [{ name: 'Plan', rows: '<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>CUBEVALUE("x",A1)</f></c></row>' }] }))))
    start.settle({ now: '2026-12-19T09:00:00', fresh: 'no' })
    expect(editedInExcel(start, []).told).toEqual(silent)
  })
  it.each(['full', 'numbers'] as const)('F11 gives a formula back that went out as a fixed number, unless somebody typed over it, in a copy that is %s', (copy) => {
    const file = rich(), same = editedInExcel(file, [{ edit: 'setCells', at: 'Revenue!A3', values: [['Europe']] }], { copy })
    expect([formulas(same.after, 'Revenue!B7 Model!B5'), shown(same.after, 'Revenue!A3')]).toEqual([formulas(file, 'Revenue!B7 Model!B5'), ['Europe']])
    const typed = editedInExcel(file, [{ edit: 'setCells', at: 'Revenue!B7', values: [[999]] }], { copy })
    expect([shown(typed.after, 'Revenue!B7'), formulas(typed.after, 'Revenue!B7')]).toEqual([[999], [undefined]])
    expect(typed.told.asks).toHaveLength(copy === 'numbers' ? 1 : 0)
  })
  it('F11 takes over a pivot table that was changed in Excel, with its numbers', () => {
    const relation = (id: string, kind: string, target: string): string => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${target}"/>`, path = 'xl/pivotTables/pivotTable1.xml', main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    const start = openSheet(saveSnapshot(opened(madeFile({
      sheets: [{ name: 'Deals', rows: '<row r="1"><c r="A1" t="str"><v>Team</v></c><c r="B1" t="str"><v>Price</v></c></row><row r="2"><c r="A2" t="str"><v>East</v></c><c r="B2"><v>5</v></c></row>' }, { name: 'Summary', rows: '<row r="3"><c r="A3" t="str"><v>East</v></c><c r="B3"><v>5</v></c></row>', relations: relation('r1', 'pivotTable', '../pivotTables/pivotTable1.xml') }],
      parts: {
        [path]: `<pivotTableDefinition ${main} name="ByTeam" cacheId="3"><location ref="A3:B3" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>`, 'xl/pivotTables/_rels/pivotTable1.xml.rels': relation('r1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml'),
        'xl/pivotCache/pivotCacheDefinition1.xml': `<pivotCacheDefinition ${main}><cacheSource type="worksheet"><worksheetSource ref="A1:B2" sheet="Deals"/></cacheSource></pivotCacheDefinition>`,
      },
    }))))
    const mine = start.save(), gave = written(start.reader).bytes, inExcel = (text: string): string => text.replace('cacheId="3"', 'cacheId="9" rowGrandTotals="0"').replace(/(<c r="B3"[^>]*>)<v>5<\/v>/, '$1<v>8</v>')
    expect(partIn(gave, path)).toContain('cacheId="3"')
    const { told, after } = brought(mine, gave, savedByExcel(rewritten(gave, inExcel))), back = written(after.reader).bytes
    expect([told.notes, shown(after, 'Summary!B3'), partIn(back, path).includes('cacheId="3"'), partIn(back, path).includes('rowGrandTotals="0"')]).toEqual([[], [8], true, true])
  })
  it('F11 sorts here what was sorted in Excel, with the links', () => {
    const rows = Array.from({ length: 30 }, (_, i) => [`Line ${String(i + 1).padStart(2, '0')}`, (i * 37) % 101, `Owner ${i}`]), file = made({ Plan: { A1: 'Line', B1: 'FY26', C1: 'Who' } })
    doing(file, { edit: 'setCells', at: 'Plan!A2', values: rows }, { edit: 'citeSource', at: 'Plan!B4', web: 'https://example.com/' })
    const { told, after } = editedInExcel(file, [{ edit: 'sort', range: 'Plan!A1:C31', by: [{ column: 'FY26' }] }]), [source] = after.reader.margin.sources, at = source === undefined ? undefined : after.reader.addressOf(source.at)
    expect([told.asks, told.edits.map((e) => e.edit)]).toEqual([[], ['sort']])
    expect(shown(after, at ?? '')).toEqual([74])
  })
})
