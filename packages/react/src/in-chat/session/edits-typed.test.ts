import { describe, expect, it } from 'vitest'
import type { Look, Part } from '../states/viewing.ts'
import { editsFor, standing, stretchOf } from './edits-typed.ts'

const part: Part = { place: "'My sheet'!A1:F20", name: 'My sheet', width: 100, height: 100, picture: '', spots: [], turns: { number: 1, of: 1 }, further: {}, notExact: [], grid: { sheet: 'My sheet', rows: [], columns: [], date1904: false, cells: [{ at: 'B2', shown: '12%', value: 0.12, format: '0%' }, { at: 'B3', shown: '40', value: 40, formula: '=B1+B2' }] } }
const look = (more: Partial<Look> = {}): Look => ({ title: 'Budget', type: 'spreadsheet', revision: 3, seen: 's', mayEdit: true, part, old: [], ...more })

describe('what a person types in the chat, as an edit', () => {
  it('T20 reads a cell as the full editor does, and names its sheet', () => {
    expect(standing(part, 'B2')).toMatchObject({ text: '12%', place: "'My sheet'!B2" })
    expect(standing(part, 'B3')?.text).toBe('=B1+B2')
    expect(editsFor({ spot: 'B2', text: '15%', before: '12%', look: look() }, false)).toEqual([{ edit: 'setCells', at: "'My sheet'!B2", values: [[0.15]] }])
    for (const text of ['-5', '-5%']) expect(editsFor({ spot: 'B2', text, before: '12%', look: look() }, false)).toEqual([{ edit: 'setCells', at: "'My sheet'!B2", values: [[-0.05]] }])
    expect(editsFor({ spot: 'C9', text: '1,200', before: '', look: look() }, false)).toEqual([{ edit: 'setCells', at: "'My sheet'!C9", values: [[1200]] }, { edit: 'setStyle', range: "'My sheet'!C9", numberFormat: '#,##0' }])
    expect(editsFor({ spot: 'C9', text: '', before: 'x', look: look() }, false)).toEqual([{ edit: 'setCells', at: "'My sheet'!C9", values: [[null]] }])
  })
  it('T20 finds the letters that are different, and never halves one', () => {
    expect(stretchOf('Revenue grew 12%', 'Revenue grew 14%')).toEqual({ from: 14, to: 15, text: '4' })
    expect(stretchOf('aaa', 'aaaa')).toEqual({ from: 3, to: 3, text: 'a' })
    expect(stretchOf('abc', '')).toEqual({ from: 0, to: 3, text: '' })
    expect(stretchOf('a\u{1F600}b', 'a\u{1F601}b')).toEqual({ from: 1, to: 3, text: '\u{1F601}' })
  })
  it('T20 keeps a new line inside the same paragraph of a document, and begins a new one on a slide', () => {
    const { grid: _grid, ...page } = part, text = { spot: 'p1', text: 'a\nb', before: 'ab' }
    expect(editsFor({ ...text, look: look({ type: 'document', part: page }) }, false)).toMatchObject([{ at: 'p1', text: '\v', part: { from: 1, to: 1 } }])
    expect(editsFor({ ...text, look: look({ type: 'deck', part: page }) }, true)).toMatchObject([{ at: 'p1', text: '\n', linksMayGo: true }])
  })
})
