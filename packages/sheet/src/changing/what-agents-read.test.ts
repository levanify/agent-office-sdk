import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import type { WorkbookReader } from '../model/workbook.ts'
import { checksOf, withoutSource } from '../read/checks.ts'
import { differencesOf } from '../read/differences.ts'
import { markOf } from '../read/marks.ts'
import { placeAt } from '../read/places.ts'
import { readSheet, type ReadAsk, type SheetPart } from '../read/read-workbook.ts'
import { searchEntries } from '../read/search-entries.ts'
import { valueAt } from '../read/values-at.ts'
import { atNine, calculated, contextOf, copyOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'

const rich = calculated()
let count = 0
const edit = (file: OpenSheet, name: string, input: Readonly<Record<string, unknown>>): void => { done(file.request([{ edit: name, ...input }], contextOf('u_1', `r${++count}x`), atNine)) }
function read(book: WorkbookReader, what: ReadAsk['what'], place?: string, more: { readonly after?: string; readonly limit?: number } = {}): SheetPart {
  const said = readSheet(book, { what, place, after: more.after, limit: more.limit ?? 100, role: 'editor' })
  if (isRefusal(said)) throw new Error(said.message)
  return said
}
const mark = (file: OpenSheet, address: string): string => { const place = placeAt(file.reader, address); return place === undefined ? 'nowhere' : markOf(file.reader, place) ?? 'nothing' }

describe('what an agent reads of a spreadsheet', () => {
  it('T01 the outline names each sheet, block of numbers, table, drawing and name, without any numbers', () => {
    const { outline = [] } = read(openSheet(rich).reader, 'outline')
    expect(outline.map((o) => o.place)).toEqual(expect.arrayContaining(['Revenue', 'Revenue!A2:H12', 'Deals!A1:D4', "'Q1 Notes'", 'Model', 'AllRevenue']))
    expect(outline.find((o) => o.place === 'Deals!A1:D4')?.title).toBe('Table Deals: Company, Price, Units, Value')
    expect(outline.find((o) => o.place === 'Input')?.title).toContain('protected')
  })
  it('T01 content comes in pages that join up to the whole range', () => {
    const { reader } = openSheet(rich), whole = read(reader, 'content', 'Revenue!A2:D12'), pages: unknown[] = []
    for (let after: string | undefined, more = true; more;) { const page = read(reader, 'content', 'Revenue!A2:D12', { limit: 4, ...(after === undefined ? {} : { after }) }); pages.push(...page.cells ?? []); after = page.next; more = after !== undefined }
    expect(pages).toEqual(whole.cells)
    expect(whole.cells?.[1]?.[3]).toMatchObject({ state: 'calculated', shown: '10.0%', formula: '=C3/B3-1' })
  })
  it('T01 a place that is not there is refused with what there is', () => {
    const said = readSheet(openSheet(rich).reader, { what: 'content', place: 'Costs!A1', after: undefined, limit: 10, role: 'editor' })
    expect(isRefusal(said) && said.message).toContain('The sheets are: Revenue, Deals')
  })
  it('P05 comments are read by commenters and not by viewers', () => {
    const { reader } = openSheet(rich), comments = (role: ReadAsk['role']): number => { const said = readSheet(reader, { what: 'comments', place: undefined, after: undefined, limit: 10, role }); return isRefusal(said) ? -1 : said.comments?.length ?? 0 }
    expect([comments('commenter'), comments('viewer')]).toEqual([1, 0])
  })
  it('L08 a trace ends at typed numbers and at their sources', () => {
    const steps = read(openSheet(rich).reader, 'trace', 'Revenue!B12').sources ?? []
    expect(steps.map((s) => s.place)).toEqual(expect.arrayContaining(['Revenue!B12', 'Revenue!B7', 'Revenue!B11', 'Revenue!B3:B6', 'Revenue!B8', 'Revenue!B9']))
    expect(steps[0]?.from).toContain('=B7-B11')
  })
  it('L03 a mark stays after an unrelated edit and after rows move, and changes with the number, its heading, its label or its source', () => {
    const start = openSheet(rich), before = mark(start, 'Revenue!B3')
    edit(start, 'setCells', { at: 'Deals!B2', values: [[6]] })
    edit(start, 'setCells', { at: 'Revenue!C3', values: [[111]] })
    expect(mark(start, 'Revenue!B3')).toBe(before)
    edit(start, 'insertRows', { before: 'Revenue!1', count: 2 })
    expect(mark(start, 'Revenue!B5')).toBe(before)
    for (const [name, input] of [['setCells', { at: 'Revenue!B3', values: [[101]] }], ['setCells', { at: 'Revenue!B2', values: [['FY24']] }], ['setCells', { at: 'Revenue!A3', values: [['Africa']] }], ['setCells', { at: 'Revenue!A1', values: [['Revenue, $ in thousands']] }], ['setStyle', { range: 'Revenue!B3', numberFormat: '0%' }], ['citeSource', { at: 'Revenue!B3', web: 'https://example.com/' }]] as const) {
      const file = openSheet(rich)
      edit(file, name, input)
      expect(mark(file, 'Revenue!B3'), JSON.stringify(input)).not.toBe(before)
    }
  })
  it('E09 distinguishes number formats and text styling even when the underlying value is unchanged', () => {
    const file = openSheet(rich)
    edit(file, 'setCells', { at: 'Revenue!G9', values: [[0.125]] })
    const before = copyOf(file.reader)
    edit(file, 'setStyle', { range: 'Revenue!G9', numberFormat: '0.0%' })
    expect(differencesOf(before, file.reader)).toContainEqual(expect.objectContaining({ place: 'Revenue!G9', category: 'format', before: expect.objectContaining({ value: 0.125, shown: '0.125' }), after: expect.objectContaining({ value: 0.125, shown: '12.5%' }) }))
    const percent = copyOf(file.reader)
    edit(file, 'setStyle', { range: 'Revenue!G9', font: { bold: true } })
    expect(differencesOf(percent, file.reader)).toMatchObject([{ place: 'Revenue!G9', category: 'style' }])
    const bold = copyOf(file.reader)
    edit(file, 'setStyle', { range: 'Revenue!G9', font: { bold: true } })
    expect(differencesOf(bold, file.reader)).toEqual([])
  })
  it('E09 differences name what changed by where it stands now, also after rows moved', () => {
    const file = openSheet(rich), before = copyOf(file.reader)
    edit(file, 'insertRows', { before: 'Revenue!3', count: 1 })
    edit(file, 'setCells', { at: 'Revenue!B4', values: [[105]] })
    const found = differencesOf(before, file.reader), places = found.map((d) => d.place)
    expect(found.find((d) => d.place === 'Revenue!B4')).toMatchObject({ before: { value: 100 }, after: { value: 105 } })
    expect(places).not.toContain('Revenue!B5')
    expect(differencesOf(before, before)).toEqual([])
  })
  it('L06 numbers without a source are listed, and years and cited numbers are not', () => {
    const file = openSheet(rich), places = (): readonly string[] => withoutSource(file.reader).filter((c) => c.kind === 'no_source').map((c) => c.place)
    expect(places()).toContain('Revenue!B3')
    expect(places()).not.toContain('Revenue!B9')
    edit(file, 'citeSource', { at: 'Revenue!B3', web: 'https://example.com/' })
    edit(file, 'setCells', { at: 'Revenue!J2', values: [[2025, 2026]] })
    expect(places()).not.toContain('Revenue!B3')
    expect(places()).not.toContain('Revenue!J2')
  })
  it('T04 checks find an error, and a formula that differs from its neighbours', () => {
    const file = openSheet(rich)
    edit(file, 'setCells', { at: 'Revenue!J3', values: [['=B3*2', '=C3*2'], ['=B4*2', '=C4*2'], ['=B5+9', '=C5*2'], ['=B6*2', '=C6*2'], ['=1/0', 1]] })
    const found = checksOf(file.reader)
    expect(found.filter((c) => c.kind === 'error').map((c) => [c.place, c.value])).toEqual([['Revenue!J7', '#DIV/0!']])
    expect(found.filter((c) => c.kind === 'differs').map((c) => c.place)).toContain('Revenue!J5')
  })
  it('T07 search holds the words of rows and the numbers typed beside them by their place, and no calculated number', () => {
    const entries = searchEntries(openSheet(rich).reader)
    expect(entries.find((e) => e.text.includes('Operating cost'))).toMatchObject({ shownAt: 'Revenue!A9:C9' })
    expect(entries.find((e) => e.text.includes('AMER'))?.text).toContain('200 | 230')
    expect(entries.filter((e) => e.place.startsWith('w_') && /\b340\b/.test(e.text))).toEqual([])
  })
  it('L03 a linked range says when one of its numbers is out of date', () => {
    const { reader } = openSheet(rich)
    expect(valueAt(reader, 'Revenue!B3:C4')).toMatchObject({ old: false, shown: [['100', '110'], ['200', '230']] })
    expect(valueAt(reader, 'Gone!A1')).toBeUndefined()
  })
})
