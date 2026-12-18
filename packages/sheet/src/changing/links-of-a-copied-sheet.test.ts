import { describe, expect, it } from 'vitest'
import { traceOf } from '../read/trace.ts'
import { again, atNine, contextOf, done, openSheet, shown, type OpenSheet } from './on-the-rich-workbook.ts'
import { stateText } from './state-text.ts'
import { doing, made, undone } from './trying-edits.ts'

const copy = { edit: 'copySheet', sheet: 'S', name: 'Copy' }
const start = (): OpenSheet => doing(made({ S: { A1: 1, B2: 41, C2: 1, D2: 2, C3: 4, D3: 5, F1: 7, G9: 8, H1: '=B2*2' }, T: { A1: 1 } }),
  { edit: 'linkTo', at: 'S!B2', artifact: 'a_1', address: 'Model!C12' }, { edit: 'citeSource', at: 'S!C2:D3', web: 'https://example.com/report' }, { edit: 'citeSource', at: 'S!F:F', note: 'Our estimate' }, { edit: 'citeSource', at: 'T!A1', note: 'Elsewhere' })
const cited = (file: OpenSheet, sheet: string): readonly string[] => [...file.reader.margin.links, ...file.reader.margin.sources].map((m) => file.reader.addressOf(m.at) ?? 'gone').filter((a) => a.startsWith(`${sheet}!`)).map((a) => a.slice(sheet.length + 1)).sort()
const traced = (file: OpenSheet, sheet: string): readonly unknown[] => { const found = traceOf(file.reader, { place: `${sheet}!A1:J12`, after: undefined, limit: 100 }); return 'refused' in found ? [found.message] : found.sources.map((s) => [s.place.replace(sheet, ''), s.from]) }

describe('a copied sheet', () => {
  it('L01 L05 brings the links and the cited sources of its cells, also of a range and of a whole column', () => {
    const file = doing(start(), copy)
    expect(cited(file, 'S')).toEqual(['B2', 'C2:D3', 'F:F'])
    expect(cited(file, 'Copy')).toEqual(cited(file, 'S'))
    expect(cited(file, 'T')).toEqual(['A1'])
    expect(traced(file, 'Copy')).toEqual(traced(file, 'S'))
    expect(JSON.stringify(traced(file, 'Copy'))).toContain('https://example.com/report')
    expect([cited(again(file), 'Copy'), cited(openSheet(file.save()), 'Copy')]).toEqual([cited(file, 'S'), cited(file, 'S')])
  })
  it('L02 keeps the two sheets apart: what happens to one leaves the links of the other', () => {
    const file = doing(start(), copy, { edit: 'insertRows', before: 'S!1', count: 2 }, { edit: 'clearCells', range: 'Copy!C2', what: 'content', linksMayGo: true })
    expect(cited(file, 'S')).toEqual(['B4', 'C4:D5', 'F:F'])
    expect(cited(file, 'Copy')).not.toContain('C2:D3')
    doing(file, { edit: 'copySheet', sheet: 'Copy', name: 'Third' }, { edit: 'deleteSheet', sheet: 'S' })
    expect(cited(file, 'Third')).toEqual(cited(file, 'Copy'))
    const marks = [...file.reader.margin.links, ...file.reader.margin.sources].map((m) => m.id)
    expect(new Set(marks).size).toBe(marks.length)
  })
  it('L04 takes a new number into the linked cell of the copy', () => {
    const file = doing(start(), { edit: 'setCells', at: 'S!B2', values: [[40]], linksMayGo: true }, { edit: 'linkTo', at: 'S!B2', artifact: 'a_1', address: 'Model!C12' }, copy, { edit: 'updateLinks', links: 'all' })
    expect(shown(file, 'S!B2 Copy!B2 Copy!H1')).toEqual([41, 41, 82])
  })
  it('E08 goes with its links when it is undone, and comes back the same for everyone', () => {
    const file = start(), other = openSheet(file.save())
    expect(undone(file, copy)).toBe(true)
    const change = done(file.request([copy], contextOf(), atNine))
    other.replay(change)
    expect(stateText(other.reader)).toBe(stateText(file.reader))
  })
})
