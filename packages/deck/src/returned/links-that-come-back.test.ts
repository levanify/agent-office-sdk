import { expect, test } from 'vitest'
import { elementsOf, withAttributes, type Element } from '@office/ooxml'
import { links } from '../read/links-in.ts'
import { valueAt } from '../read/values-at.ts'
import { addedToSlide, all, nameOf, onMain, onSlide, part, renamed, said, shape, textBox, textIn, within } from './by-hand.ts'
import { givenFrom, uploadsOf, type LiveDeck, type Taken, type Upload } from './made-upload.ts'
import { rewrittenByOffice, type ByHand } from './rewritten-by-office.ts'
import { deck } from '../public.ts'

const { liveDeck, takenOver } = uploadsOf(deck)
const linked = (): LiveDeck => liveDeck().does(
  { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' }, { edit: 'linkTo', at: 'Slide 2/Table 2/B2', artifact: 'a_1', address: 'Model!C12' },
  { edit: 'addComment', at: 'Slide 2/Table 2', text: 'Really?' }, { edit: 'citeSource', at: 'Slide 3/Oval 2', web: 'https://example.com/report', quote: '120' })
const changed = (byHand: ByHand, renumbers = false, upload: Upload = givenFrom(linked()), drops = /^customXml\//, settles = true): Taken => takenOver(upload, rewrittenByOffice(upload.gave, { byHand, renumbers, drops }), settles)
const places = (live: LiveDeck): readonly string[] => [...live.deck.margin.links, ...live.deck.margin.comments, ...live.deck.margin.sources].map((l) => (live.deck.addressOf(l.at) ?? 'gone').replace(/\/link \d+$/, ''))
const atHome = ['Slide 1/Title 1', 'Slide 2/Table 2/B2', 'Slide 2/Table 2', 'Slide 3/Oval 2']

test.each([false, true])('F11 links, sources and comments survive a download and an upload (other shape numbers: %s)', (renumbers) => {
  const taken = changed((_, tree) => tree, renumbers)
  expect(taken.said).toEqual({ edits: [], asks: [], twins: [], notes: [] })
  expect(places(taken.after)).toEqual(atHome)
})
test('F11 the words around a linked number change and the number stays linked', () => {
  const taken = changed(onSlide('First point', shape('Title 1', said('Revenue grew', 'Our revenue grew by'))))
  expect(taken.asked).toEqual([])
  expect(taken.kinds).toEqual(['setText'])
  expect(places(taken.after)[0]).toBe(atHome[0])
})
test('F11 a linked number that was typed over loses its link, keeps what was typed, and a person is asked', () => {
  const before = linked(), taken = changed(onSlide('First point', shape('Title 1', said('48.2', '55'))), false, givenFrom(before))
  expect(taken.said.asks).toHaveLength(1)
  expect(taken.asked[0]).toContain('Slide 1/Title 1')
  expect(taken.after.deck.margin.links).toHaveLength(1)
  expect(JSON.stringify(taken.after.deck.tree(taken.after.deck.slides[0]?.path ?? ''))).toContain('55')
})
test('F11 a linked field that another program made plain text stays linked when its number is the same', () => {
  const flat: ByHand = (path, tree) => (path.startsWith('ppt/slides/') ? within('a:p', (p) => ({ ...p, children: elementsOf(p).map((c) => (c.name === 'a:fld' ? part('a:r', {}, ...elementsOf(c)) : c)) }))(tree) : tree)
  const taken = changed(all(flat, onSlide('First point', shape('Title 1', said('Revenue', 'Turnover')))), true)
  expect(taken.asked).toEqual([])
  expect(places(taken.after)).toEqual(atHome)
  const typed = changed(all(flat, onSlide('First point', shape('Title 1', said('48.2', '48.9')))), true)
  expect(typed.said.asks).toHaveLength(1)
})
test('F11 a linked shape that is gone, and a linked slide that is gone, are asked about', () => {
  const noShape = changed(onSlide('First point', shape('Title 1', () => []))), noSlide = changed(onMain(within('p:sldIdLst', (l) => ({ ...l, children: elementsOf(l).filter((_, i) => i !== 1) }))))
  expect(noShape.asked).toHaveLength(1)
  expect(noSlide.said.asks.map((a) => a.why).join(' ')).toMatch(/linked number.*comment/)
})
const tableRows = (change: (rows: readonly Element[]) => readonly Element[]) => within('a:tbl', (t) => ({ ...t, children: [...elementsOf(t).filter((e) => e.name !== 'a:tr'), ...change(elementsOf(t).filter((e) => e.name === 'a:tr'))] }))
test.each([false, true])('F11 a row is renamed, gets a new number and moves down, and its link still finds it or is flagged (other shape numbers: %s)', (renumbers) => {
  const taken = changed(onSlide('What we own', shape('Table 2', tableRows(([head, first, second]) => (head === undefined || first === undefined || second === undefined ? [] : [head, second, said('80', '95')(said('2026', 'Year 2026')(first))])))), renumbers)
  const at = taken.after.deck.margin.links[1]?.at ?? '', found = valueAt(taken.after.deck, at)
  expect(taken.asked.length > 0 || JSON.stringify(found).includes('48.2')).toBe(true)
  expect(places(taken.after)[1]).toBe('Slide 2/Table 2/B3')
})
const twinTable = (): Upload => givenFrom(liveDeck().does({ edit: 'addSlide', layout: 'Title Only', title: 'Twins' }).does({ edit: 'addTable', slide: 'Slide 4', position: { x: 60, y: 140, width: 600 }, content: [['Fund', 'Value'], ['North', '10'], ['North', '10'], ['South', '20']] }))
test('F11 two identical rows, where one was changed in Office, are named as twins and not guessed', () => {
  const upload = twinTable(), taken = changed(onSlide('Twins', shape('Table 2', tableRows((rows) => rows.map((r, i) => (i === 2 ? said('10', '11')(r) : r))))), true, upload)
  expect(taken.twins).toHaveLength(2)
  expect(taken.kinds).toEqual(['setTableCells'])
})
test('F11 two identical shapes, where one was changed in Office, are named as twins when the numbers are new', () => {
  const live = liveDeck().does(...[1, 2].map(() => ({ edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x: 60, y: 300, width: 100, height: 60 }, text: 'Same' })))
  let met = 0
  const taken = changed(onSlide('Same', (tree) => within('p:sp', (e) => (textIn(e) === 'Same' && ++met === 2 ? renamed('Rectangle 9', '9')(said('Same', 'Other')(e)) : textIn(e) === 'Same' ? renamed('Rectangle 8', '8')(e) : e))(tree)), true, givenFrom(live))
  expect(taken.twins.length).toBeGreaterThanOrEqual(2)
})
test('F11 a linked title that was copied in Office brings its link along, under a name of its own', () => {
  const taken = changed(onSlide('First point', shape('Title 1', (e) => [e, within('p:ph', () => part('p:ph', { type: 'body', idx: '77' }))(renamed('Title 41', '41')(e))])), false, undefined, undefined, false)
  const at = taken.after.deck.margin.links.map((l) => l.at)
  expect(at).toHaveLength(3)
  expect(new Set(at).size).toBe(3)
  expect(links(taken.after.deck).length).toBe(3)
  expect(taken.said.notes).toEqual([])
})
test('F11 a shape with a source that was cut from one slide and put on another keeps its source', () => {
  let cut: Element | undefined
  const upload = givenFrom(linked())
  rewrittenByOffice(upload.gave, { byHand: onSlide('Round', within('p:sp', (e) => { if (nameOf(e) === 'Oval 2') cut = e; return e })) })
  const taken = changed(all(onSlide('A note of', shape('Oval 2', () => [])), onSlide('What we own', (tree) => (cut === undefined ? tree : addedToSlide(renamed('Oval 12', '12')(cut))(tree)))), false, upload)
  expect(taken.asked).toEqual([])
  expect(places(taken.after)[3]).toBe('Slide 2/Oval 12')
})
test('F11 a linked number that was pasted into another box goes along with its link', () => {
  const taken = changed(onSlide('First point', (tree) => {
    const title = elementsOf(elementsOf(elementsOf(tree)[0] ?? tree)[0] ?? tree), fields = title.flatMap((e) => (nameOf(e) === 'Title 1' ? [e] : []))
    const number = fields.flatMap((f) => { const found: Element[] = []; within('a:fld', (e) => { found.push(e); return e })(f); return found })
    return addedToSlide(within('a:p', (p) => ({ ...p, children: [...p.children, ...number] }))(textBox('TextBox 50', '50', 'It grew ')))(shape('Title 1', within('a:p', (p) => ({ ...p, children: elementsOf(p).filter((c) => c.name !== 'a:fld') })))(tree))
  }))
  expect(taken.asked).toEqual([])
  expect(places(taken.after)[0]).toBe('Slide 1/TextBox 50')
})
test('F11 the custom data of ours that Office kept but that is old is not believed', () => {
  const upload = givenFrom(linked()), taken = changed(onSlide('What we own', (tree) => shape('Title 1', said('own', 'have'))(withAttributes(tree, {}))), true, upload, /^nothing$/)
  expect(taken.said).toMatchObject({ asks: [], notes: [] })
  expect(taken.kinds).toEqual(['setText'])
})
