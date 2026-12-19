import { isRefusal, placeFrom } from '@office/core'
import { everyElement } from '@office/ooxml'
import { links, markOf, openSnapshot, placeOf, read, saveSnapshot, shownAt, valueAt, type DeckPart, type DeckReader, type ReadAsk } from '@office/deck'
import { describe, expect, it } from 'vitest'
import { filled, reopened, TryDeck } from './try-deck.ts'

const start = filled().save(), one = { number: 48.2, shown: '$48.2m', mark: 'q/r_1|one' }, title = 'Slide 1/Title 1'
function part(deck: DeckReader, ask: Partial<ReadAsk>): DeckPart {
  const found = read(deck, { what: 'content', place: undefined, after: undefined, limit: 100, role: 'editor', ...ask })
  if (isRefusal(found)) throw new Error(found.message)
  return found
}
const text = (deck: DeckReader, place: string): string => part(deck, { place }).text?.[0]?.text ?? ''
const mark = (deck: DeckReader, address: string): string | undefined => { const place = placeOf(deck, address); return place === undefined ? undefined : markOf(deck, place) }

describe('reading a deck', () => {
  it('D03 lists slides with their layouts, then the shapes of one slide with kind, place and words', () => {
    const { deck } = new TryDeck(start), slides = part(deck, { what: 'outline' }).outline ?? [], shapes = part(deck, { what: 'outline', place: 'Slide 3' }).outline ?? []
    expect(slides.map((o) => o.title)).toEqual(['Revenue grew 12% (layout Title and Content)', 'What we own (layout Title Only)', 'Next (layout Title Only)', expect.stringContaining('Slides are 960 by 540 points')])
    expect(shapes.map((o) => o.place)).toEqual(['Slide 3', 'Slide 3/Title 1', 'Slide 3/Group 5', 'Slide 3/Oval 2', 'Slide 3/Rectangle 3', 'Slide 3/TextBox 4', 'Slide 3/Chart 6'])
    expect(shapes[5]?.title).toBe('text, at x 60, y 100, width 200, height 40: A note of 60')
  })
  it('D03 gives all of the content in pages, without losing or repeating anything', () => {
    const { deck } = new TryDeck(start), whole = part(deck, {}).text ?? [], found: string[] = []
    for (let after: string | undefined, go = true; go;) { const next = part(deck, { after, limit: 3 }); found.push(...(next.text ?? []).map((t) => t.id)); after = next.next; go = after !== undefined }
    expect(found).toEqual(whole.map((t) => t.id))
    expect(part(deck, { place: 'Slide 2/Table 2' }).cells?.[1]).toEqual([{ state: 'typed', value: '2026' }, { state: 'typed', value: '120' }, { state: 'typed', value: '80' }])
  })
  it('L06 lists numbers without a source, and passes over years, page numbers, words with digits, and what has a source', () => {
    const file = new TryDeck(start)
    file.does({ edit: 'setText', at: 'Slide 1/Content Placeholder 2', text: 'In 2026 Q3 the H2O unit of FY24 made $1,200.5m, 14% and (30)' }, { edit: 'setFooter', number: true })
    const found = new Map((part(file.deck, { what: 'trace', only: 'no_source' }).sources ?? []).map((s) => [s.place, s.value]))
    expect(found.get('Slide 1/Content Placeholder 2')).toBe('$1,200.5m, 14%, 30')
    expect([...found.keys()]).toEqual([title, 'Slide 1/Content Placeholder 2', 'Slide 3/TextBox 4', 'Slide 3/Chart 6'])
  })
  it('E03 changes the mark of what changed and of what holds it, and of nothing else', () => {
    const file = new TryDeck(start), places = ['Slide 1', title, 'Slide 2', 'Slide 2/Title 1', 'Slide 2/Table 2', 'Slide 2/Table 2/B2', 'Slide 2/Table 2/C3', 'Slide 3/Chart 6'], marks = (): readonly (string | undefined)[] => places.map((p) => mark(file.deck, p)), moved = (before: readonly (string | undefined)[]): readonly string[] => { const now = marks(); return places.filter((_, i) => now[i] !== before[i]) }
    const first = marks()
    expect(first).not.toContain(undefined)
    file.does({ edit: 'setText', at: 'Slide 2/Table 2/B2', text: '121' })
    expect(moved(first)).toEqual(['Slide 2', 'Slide 2/Table 2', 'Slide 2/Table 2/B2'])
    const second = marks()
    file.does({ edit: 'setNotes', slide: 'Slide 1', text: 'x' }, { edit: 'addSlide', layout: 'Blank', where: 'end' })
    expect(moved(second)).toEqual([])
    file.does({ edit: 'setAxis', chart: 'Slide 3/Chart 6', axis: 'values', most: 900 })
    expect(moved(second)).toEqual(['Slide 3/Chart 6'])
    expect(places.map((p) => mark(reopened(file.deck), p))).toEqual(marks())
  })
  it('A11 knows a place by its words and by its ID, and knows when it is gone', () => {
    const file = new TryDeck(start), place = placeOf(file.deck, 'Slide 2/Table 2/B2')
    expect(place === undefined ? '' : shownAt(file.deck, place)).toBe('Slide 2/Table 2/B2')
    file.does({ edit: 'deleteTableRows', table: 'Slide 2/Table 2', rows: [2] })
    expect([place === undefined ? '' : shownAt(file.deck, place), place === undefined ? '' : markOf(file.deck, place), placeOf(file.deck, 'Slide 7'), shownAt(file.deck, placeFrom('p_none/s_none'))]).toEqual([undefined, undefined, undefined, undefined])
  })
})

describe('linked numbers', () => {
  it('L01 puts a linked number in a sentence, keeps the style around it, and finds it after a trip through a file', () => {
    const file = new TryDeck(start, { linked: one })
    file.does({ edit: 'linkTo', at: title, part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' })
    const again = reopened(file.deck)
    expect([text(again, title), links(again).map((l) => [l.shownAt, l.address, l.sourcePlace, l.shown, l.mark])]).toEqual(['Revenue grew $48.2m', [[`${title}/link 1`, 'Model!C12', 'q/r_1', '$48.2m', 'q/r_1|one']]])
  })
  it('L04 updates the number in place, wherever the words around it went', () => {
    const file = new TryDeck(start, { linked: one })
    file.does({ edit: 'linkTo', at: title, part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' }, { edit: 'setText', at: title, part: { from: 0, to: 0 }, text: 'In all, ' })
    const later = new TryDeck(file.save(), { linked: { number: 51, shown: '$51.0m', mark: 'q/r_1|two' }, names: 'u' })
    later.does({ edit: 'updateLinks', links: 'all' })
    expect([text(later.deck, title), links(later.deck)[0]?.mark]).toEqual(['In all, Revenue grew $51.0m', 'q/r_1|two'])
    later.does({ edit: 'removeLink', at: title })
    expect([text(later.deck, title), links(later.deck)]).toEqual(['In all, Revenue grew $51.0m', []])
  })
  it('L04 refuses to type over a linked number unless the link may go, and refuses a source that cannot be opened', () => {
    const file = new TryDeck(start, { linked: one }), shut = new TryDeck(start)
    file.does({ edit: 'linkTo', at: title, part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' })
    expect(file.tries({ edit: 'setText', at: title, text: 'Typed over' })).toMatchObject({ refused: 'invalid' })
    const undo = file.does({ edit: 'setText', at: title, text: 'Typed over', linksMayGo: true })
    expect(links(file.deck)).toEqual([])
    file.shared.takeBack(undo)
    expect(links(file.deck)).toHaveLength(1)
    expect(shut.tries({ edit: 'linkTo', at: title, artifact: 'a_1', address: 'Model!C12' })).toMatchObject({ refused: 'invalid' })
  })
  it('L05 traces a slide to its links and sources', () => {
    const file = new TryDeck(start, { linked: one })
    file.does({ edit: 'linkTo', at: title, part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' })
    expect(part(file.deck, { what: 'trace', place: 'Slide 1' }).sources).toEqual([{ place: `${title}/link 1`, from: 'Linked from another file', kind: 'linked', link: file.deck.margin.links[0]?.id, value: '$48.2m' }])
    const cited = part(file.deck, { what: 'trace', place: 'Slide 2' }).sources ?? []
    expect(cited.map(({ value, ...its }) => ({ ...its, hasValue: typeof value === 'string' }))).toEqual([{ place: 'Slide 2/Table 2', from: 'A source, https://example.com/report as cited on 2026-12-19, "120"', kind: 'cited', hasValue: true }])
  })
  it('L02 gives other files the value of a cell or a text of a slide, as a number only when it is one', () => {
    const { deck } = new TryDeck(start)
    expect([valueAt(deck, 'Slide 2/Table 2/B2')?.rows, valueAt(deck, title)?.rows, valueAt(deck, 'Slide 2/Table 2')?.rows.length, valueAt(deck, 'Slide 1'), valueAt(deck, 'Slide 2/Table 2/B2')?.mark === mark(deck, 'Slide 2/Table 2/B2')]).toEqual([[[{ kind: 'number', number: 120 }]], [[{ kind: 'text', text: 'Revenue grew 12%' }]], 3, undefined, true])
  })
  it('L07 keeps the link of a copied shape and of a copied slide', () => {
    const file = new TryDeck(start, { linked: one })
    file.does({ edit: 'linkTo', at: 'Slide 3/TextBox 4', part: { find: '60' }, artifact: 'a_1', address: 'Model!C12' }, { edit: 'copyShapes', shapes: ['Slide 3/TextBox 4'], to: 'Slide 1' }, { edit: 'duplicateSlide', slide: 'Slide 3' })
    expect(new Set(links(file.deck).map((l) => l.shownAt.split('/')[0]))).toEqual(new Set(['Slide 1', 'Slide 3', 'Slide 4']))
    expect(saveSnapshot(openSnapshot(file.save()))).toEqual(file.save())
  })
})

describe('tables with numbers', () => {
  const linkedCell = { linked: { artifact: 'a_1', address: 'Model!C12' } }, sides = (file: TryDeck, shape: string): readonly (readonly string[])[] => {
    const found = file.shapes(1).find((s) => s.name === shape)?.element, rows = found === undefined ? [] : [...everyElement(found)].filter((e) => e.name === 'a:tr')
    return rows.map((row) => [...everyElement(row)].filter((e) => e.name === 'a:tc').map((cell) => [...everyElement(cell)].find((e) => e.name === 'a:pPr')?.attributes['algn'] ?? 'l'))
  }
  it('D09 puts a column of numbers and its heading on the right, and the names on the left', () => {
    const file = new TryDeck(undefined, { linked: { number: 48.2, shown: '48.2', mark: 'q|one' } })
    file.does({ edit: 'addSlide', layout: 'Title Only' }, { edit: 'addTable', slide: 'Slide 1', name: 'Value', position: { x: 60, y: 140, width: 560 }, content: [['Year', 'Revenue', 'Remark', 'EBITDA'], ['2026', '(1,204.5)', '12 shops', linkedCell], ['2027', 'n.a.', '', '-']] })
    expect(sides(file, 'Value')).toEqual([['l', 'r', 'l', 'r'], ['l', 'r', 'l', 'r'], ['l', 'r', 'l', 'r']])
  })
  it('L01 leaves a column of linked words on the left', () => {
    const file = new TryDeck(undefined, { linked: { number: 48.2, shown: 'Net debt', mark: 'q|one' } })
    file.does({ edit: 'addSlide', layout: 'Title Only' }, { edit: 'addTable', slide: 'Slide 1', name: 'Value', position: { x: 60, y: 140, width: 560 }, content: [['Year', 'Name'], ['2026', linkedCell]] })
    expect(sides(file, 'Value')).toEqual([['l', 'l'], ['l', 'l']])
  })
  it('L01 takes linked numbers as cells of a new table, of other cells and of new rows and columns, and follows them', () => {
    const file = new TryDeck(undefined, { linked: { number: 48.2, shown: '48.2', mark: 'q|one' } }), words = (): unknown => part(file.deck, { place: 'Slide 1/Value' }).cells?.map((row) => row.map((cell) => ('value' in cell ? cell.value : cell)))
    file.does({ edit: 'addSlide', layout: 'Title Only' })
    const start = file.save(), all = file.does(
      { edit: 'addTable', slide: 'Slide 1', name: 'Value', position: { x: 60, y: 140, width: 560 }, content: [['Year', 'Revenue'], ['2026', linkedCell]] }, { edit: 'insertTableRows', table: 'Slide 1/Value', before: 3, content: [['2027', linkedCell]] },
      { edit: 'insertTableColumns', table: 'Slide 1/Value', before: 3, content: [['EBITDA'], [linkedCell], ['5']] }, { edit: 'setTableCells', table: 'Slide 1/Value', cells: 'C3', content: [[linkedCell]] })
    expect(words()).toEqual([['Year', 'Revenue', 'EBITDA'], ['2026', '48.2', '48.2'], ['2027', '48.2', '48.2']])
    expect(file.deck.margin.links.length).toBe(4)
    expect(links(file.deck).map((l) => l.shownAt).sort()).toEqual(['B2', 'B3', 'C2', 'C3'].map((cell) => `Slide 1/Value/${cell}/link 1`))
    file.shared.takeBack(all)
    expect(file.save()).toEqual(start)
  })
  it('L01 makes no table when one of its numbers is not there', () => {
    const file = new TryDeck()
    file.does({ edit: 'addSlide', layout: 'Title Only' })
    expect(file.tries({ edit: 'addTable', slide: 'Slide 1', position: { x: 60, y: 140, width: 560 }, content: [['Revenue', linkedCell]] })).toMatchObject({ refused: 'invalid' })
    expect(file.names(1)).toEqual(['Title 1'])
  })
})
