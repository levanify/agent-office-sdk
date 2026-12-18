import { isRefusal } from '@office/core'
import { openSnapshot, readDeck, saveSnapshot, shapesOn, valueAt, type DeckReader } from '@office/deck'
import { describe, expect, it } from 'vitest'
import { withSlide } from './known-decks.ts'
import { asFile, filled, TryDeck, type Asked } from './try-deck.ts'

const start = filled().save(), table = 'Slide 2/Table 2', one = { number: 48.2, shown: '48.2', mark: 'q/r_1|one' }, two = { number: 70, shown: '70', mark: 'q/r_1|two' }
const shown = (deck: DeckReader, at: string): string => valueAt(deck, at)?.shown[0]?.[0] ?? ''
const said = (file: TryDeck, edit: Asked): string => { const done = file.tries(edit); return isRefusal(done) ? done.message : 'done' }
const placed = ({ deck }: TryDeck): readonly (string | undefined)[] => [...deck.margin.links, ...deck.margin.sources].map((x) => deck.addressOf(x.at))
const linkedAt = (cell: string): TryDeck => { const file = new TryDeck(start, { linked: one }); file.does({ edit: 'removeSource', at: table }, { edit: 'linkTo', at: `${table}/${cell}`, artifact: 'a_1', address: 'Model!C12' }, { edit: 'citeSource', at: `${table}/${cell}`, web: 'https://example.com/' }); return file }
const updated = (file: TryDeck): TryDeck => { const next = new TryDeck(file.save(), { linked: two, names: 'u' }); next.does({ edit: 'updateLinks', links: 'all' }); return next }

describe('a linked number in a table', () => {
  it('L02 goes with its words when cells are merged or split, and rows or columns are deleted', () => {
    const merge = (cells: string, go = true): Asked => ({ edit: 'mergeTableCells', table, cells, merge: go }), rows = (...n: readonly number[]): Asked => ({ edit: 'deleteTableRows', table, rows: n }), columns = (...n: readonly number[]): Asked => ({ edit: 'deleteTableColumns', table, columns: n })
    const cases: readonly (readonly [string, readonly Asked[], string])[] = [['B1', [merge('A1:B1')], 'A1'], ['B2', [merge('A1:C3')], 'A1'], ['A1', [merge('A1:B2'), rows(1)], 'A1'], ['A1', [merge('A1:B2'), columns(1)], 'A1'], ['C3', [merge('B2:C3'), rows(2)], 'B2'], ['C3', [merge('B2:C3'), merge('B2', false)], 'B2'], ['C3', [rows(1), columns(1)], 'B2']]
    for (const [cell, edits, at] of cases) {
      const file = linkedAt(cell), before = file.save(), changes = edits.map((e) => file.does(e))
      expect([cell, placed(file)]).toEqual([cell, [`${table}/${at}/link 1`, `${table}/${at}`]])
      expect([cell, shown(updated(file).deck, `${table}/${at}/link 1`)]).toEqual([cell, '70'])
      for (const change of changes.toReversed()) file.shared.takeBack(change)
      expect(file.save()).toEqual(before)
    }
  })
  it('L04 calls no link current whose number is not on the slide any more', () => {
    const file = linkedAt('C3')
    file.does({ edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' }, { edit: 'deleteTableRows', table, rows: [3] })
    const next = updated(file)
    expect(next.deck.margin.links.filter((l) => l.shown === '70').map((l) => next.deck.addressOf(l.at))).toEqual(['Slide 1/Title 1/link 1'])
    expect(said(new TryDeck(file.save(), { linked: two }), { edit: 'updateLinks', links: [file.deck.margin.links.find((l) => file.deck.addressOf(l.at) !== 'Slide 1/Title 1/link 1')?.id] })).toContain('not on a slide any more')
  })
  it('D09 refuses to write to a covered cell, and names the cell that can be written to', () => {
    const file = new TryDeck(start, { linked: one })
    file.does({ edit: 'mergeTableCells', table, cells: 'A1:B2', merge: true })
    for (const edit of [{ edit: 'setText', at: `${table}/B2`, text: 'x' }, { edit: 'setText', at: `${table}/B1`, text: 'x' }, { edit: 'setTextStyle', at: `${table}/A2`, style: { bold: true } }, { edit: 'setParagraphStyle', at: `${table}/A2`, style: { align: 'right' } }, { edit: 'setHyperlink', at: `${table}/A2`, to: 'https://example.com/' }, { edit: 'linkTo', at: `${table}/A2`, artifact: 'a_1', address: 'Model!C12' }, { edit: 'setTableCells', table, cells: 'B2', content: [['x']] }]) expect([edit.edit, said(file, edit)]).toEqual([edit.edit, expect.stringMatching(/covered by a merged cell.*A1/)])
  })
  it('D07 replaces words where they are seen, and not in a covered cell', () => {
    const covered = withSlide(asFile(new TryDeck(start).deck), 2, (xml) => xml.replace(/<a:tc>(?=(?:(?!<a:tc>).)*Revenue)/s, '<a:tc hMerge="1">').replace('<a:tc>', '<a:tc gridSpan="2">')), file = new TryDeck(saveSnapshot(readDeck(covered).deck))
    expect(said(file, { edit: 'replaceText', find: 'Revenue', replacement: 'Sales', in: ['Slide 2'] })).toContain('is nowhere')
  })
})

describe('positions in a text', () => {
  const family = '\u{1F468}\u200D\u{1F469}\u200D\u{1F467}', words = `A\u{1F600}Be\u0301C${family}D`
  const titled = (): TryDeck => { const file = new TryDeck(start, { linked: one }); file.does({ edit: 'setText', at: 'Slide 1/Title 1', text: words }); return file }
  it('D07 refuses a position inside one sign, such as an emoji or a letter with its accent, and says where it begins and ends', () => {
    const at = 'Slide 1/Title 1', inside = [2, 5, 8, 9, 12]
    for (const from of inside) for (const part of [{ from, to: from }, { from: 0, to: from }, { from, to: words.length }]) for (const edit of [{ edit: 'setText', at, text: 'X', part }, { edit: 'setTextStyle', at, part, style: { bold: true } }, { edit: 'setHyperlink', at, part, to: 'https://example.com/' }, { edit: 'linkTo', at, part, artifact: 'a_1', address: 'Model!C12' }]) expect([from, edit.edit, said(titled(), edit)]).toEqual([from, edit.edit, expect.stringContaining('in the middle of one sign')])
    expect(said(titled(), { edit: 'setText', at, text: 'X', part: { from: 2, to: 2 } })).toContain('Take 1 or 3')
    for (const from of [0, 1, 3, 4, 6, 7, 15, 16]) { const file = titled(); file.does({ edit: 'setText', at, text: 'X', part: { from, to: from } }); expect(shown(file.deck, at)).toBe(`${words.slice(0, from)}X${words.slice(from)}`) }
  })
  it('D07 finds no half of a sign', () => {
    const at = 'Slide 1/Title 1'
    for (const find of ['\uD83D', '\uDE00', 'e', '\u0301', '\u{1F468}']) {
      expect([find, said(titled(), { edit: 'setText', at, text: 'x', part: { find } })]).toEqual([find, expect.stringContaining('is not in that text')])
      expect([find, said(titled(), { edit: 'replaceText', find, replacement: 'x', in: ['Slide 1'], matchCase: true })]).toEqual([find, find === 'e' ? 'done' : expect.stringContaining('is nowhere')])
    }
    const file = titled()
    file.does({ edit: 'replaceText', find: 'e', replacement: 'x' })
    expect([shown(file.deck, at), shapesOn(openSnapshot(file.save()).tree(file.deck.slides[0]?.path ?? '')).length]).toEqual([words, 2])
  })
})
