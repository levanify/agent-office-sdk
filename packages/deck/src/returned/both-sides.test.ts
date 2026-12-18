import { expect, test } from 'vitest'
import { elementsOf, mapElements, withAttributes, type Element } from '@office/ooxml'
import { deck } from '../public.ts'
import { addedToSlide, all, onMain, onSlide, part, said, shape, textBox, textIn, within } from './by-hand.ts'
import { givenFrom, uploadsOf, type LiveDeck } from './made-upload.ts'
import { rewrittenByOffice, type ByHand } from './rewritten-by-office.ts'

const { opened, liveDeck, madeDeck, takenOver } = uploadsOf(deck)
const wordsOn = (live: LiveDeck, slide: number): string => textIn(live.deck.tree(live.deck.slides[slide - 1]?.path ?? '') ?? part('none'))
const spots = (tree: Element, change: (value: number) => number): Element => mapElements(tree, (e) => (e.name === 'a:off' || e.name === 'a:ext' ? withAttributes(e, Object.fromEntries(Object.entries(e.attributes).map(([name, value]) => [name, String(change(Number(value)))]))) : e))
const flattened: ByHand = (path, tree) => (path.startsWith('ppt/slides/') ? spots(within('a:p', (p) => ({ ...p, children: elementsOf(p).map((c) => (c.name === 'a:fld' ? part('a:r', {}, ...elementsOf(c)) : c)) }))(tree), (n) => Math.round(n / 360) * 360) : tree)
const twoSides = () => {
  const before = liveDeck().does({ edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' }), upload = givenFrom(before), came = rewrittenByOffice(upload.gave, { renumbers: true, byHand: all(onSlide('First point', shape('Content Placeholder 2', said('First point', 'First thing'))), onSlide('What we own', shape('Table 2', said('80', '85'))), onSlide('Round', addedToSlide(textBox('TextBox 20', '20', 'From Office')))) })
  return { before, taken: takenOver(upload, came) }
}

test('F11 somebody edits the live deck while PowerPoint edits the download, and nothing of either side is lost', () => {
  const { before, taken } = twoSides()
  const online = opened(before.save(), 'on').does({ edit: 'setTableCells', table: 'Slide 2/Table 2', cells: 'A1:A1', content: [['Period']] }, { edit: 'setShapeStyle', shapes: ['Slide 3/Oval 2'], look: { fill: { theme: 'accent4' } } }, { edit: 'addSlide', layout: 'Title Only', title: 'Added online' }).accept(taken.said)
  expect(wordsOn(online, 1)).toContain('First thing')
  expect(wordsOn(online, 2)).toContain('Period')
  expect(wordsOn(online, 2)).toContain('85')
  expect(wordsOn(online, 3)).toContain('From Office')
  expect(wordsOn(online, 4)).toContain('Added online')
  expect(JSON.stringify(online.deck.tree(online.deck.slides[2]?.path ?? ''))).toContain('accent4')
  expect(online.deck.margin.links.map((l) => online.deck.addressOf(l.at)?.startsWith('Slide 1/Title 1'))).toEqual([true])
})
test('F11 changes that do not belong together are edits of their own, so that one of them can be turned down', () => {
  const { before, taken } = twoSides()
  expect([...taken.kinds].sort()).toEqual(['addShape', 'setTableCells', 'setText'])
  for (const edit of taken.said.edits) expect(() => opened(before.save()).accept({ ...taken.said, edits: [edit] })).not.toThrow()
})
test('F11 opening and saving in LibreOffice, which makes fields plain and rounds places, gives no edits and keeps the link', () => {
  const upload = givenFrom(liveDeck().does({ edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' })), taken = takenOver(upload, rewrittenByOffice(upload.gave, { program: 'LibreOffice', renumbers: true, byHand: flattened }))
  expect(taken.said).toEqual({ edits: [], asks: [], twins: [], notes: [] })
})
test('F11 changes made in LibreOffice are taken over, and what it cannot keep stays as it was', () => {
  const upload = givenFrom(liveDeck().does({ edit: 'setSlide', slide: 'Slide 2', section: 'Middle' })), taken = takenOver(upload, rewrittenByOffice(upload.gave, { program: 'LibreOffice', renumbers: true, byHand: all(flattened, onSlide('First point', shape('Title 1', said('Revenue', 'Turnover'))), onSlide('Round', shape('Rectangle 3', within('a:off', (e) => withAttributes(e, { x: '5400000' })))), onMain((main) => ({ ...main, children: elementsOf(main).filter((e) => e.name !== 'p:extLst') }))) }))
  expect([...taken.kinds].sort()).toEqual(['setPosition', 'setText'])
  expect(taken.after.deck.sections.map((s) => s.name)).toContain('Middle')
})
test.each([false, true])('F11 a linked chart whose numbers were typed over in Office keeps the typed numbers, and a person is asked (other shape numbers: %s)', (renumbers) => {
  const chart = 'Slide 1/Chart 3', before = liveDeck().does({ edit: 'addChart', on: 'Slide 1', kind: 'column', data: { artifact: 'a_1', labels: ['2024'], series: [{ name: 'Services', values: 'Model!C12' }] } }), theirs = opened(before.save(), 'q').does({ edit: 'setChartData', chart, data: { labels: ['2024'], series: [{ name: 'Services', values: [55] }] } })
  expect(before.deck.margin.links).toHaveLength(1)
  const taken = takenOver(givenFrom(before), rewrittenByOffice(givenFrom(theirs).gave, { renumbers }))
  expect(taken.asked).toEqual([chart])
  expect(JSON.stringify(taken.after.deck.charts.files(taken.after.deck.margin.links[0]?.at ?? taken.said.asks[0]?.place ?? ''))).toContain('55')
})
test('F11 two identical slides, where one was changed in Office, are named as twins when PowerPoint gave new numbers', () => {
  const upload = givenFrom(liveDeck().does({ edit: 'addSlide', layout: 'Title Only', title: 'Same' }, { edit: 'addSlide', layout: 'Title Only', title: 'Same' }))
  let met = 0
  const taken = takenOver(upload, rewrittenByOffice(upload.gave, { program: 'LibreOffice', renumbers: true, byHand: (path, tree) => (path.startsWith('ppt/slides/') && textIn(tree) === 'Same' && ++met === 1 ? said('Same', 'Same but more')(tree) : path === 'ppt/presentation.xml' ? within('p:sldIdLst', (l) => ({ ...l, children: elementsOf(l).map((e, i) => withAttributes(e, { id: String(700 + i) })) }))(tree) : tree) }))
  expect(taken.twins).toEqual(['Slide 4', 'Slide 5'])
  expect(taken.kinds).toEqual(['setText'])
})
test('F11 a chart that Office replaced with something that we do not know is taken over as it is', () => {
  const taken = takenOver(madeDeck(), rewrittenByOffice(madeDeck().gave, { byHand: onSlide('Round', shape('Chart 5', within('a:graphicData', (g) => withAttributes({ ...g, children: [part('x:thing', { 'xmlns:x': 'urn:strange' })] }, { uri: 'urn:strange' })))) }))
  expect(taken.kinds).toEqual(['addShape', 'deleteShapes'])
  expect(JSON.stringify(taken.after.deck.tree(taken.after.deck.slides[2]?.path ?? ''))).toContain('urn:strange')
})
test('F11 LibreOffice drops slide numbers and squeezes the space around words: both stay as they were, and the notes say so', () => {
  const upload = givenFrom(liveDeck().does({ edit: 'setFooter', number: true, text: 'Confidential' })), isFoot = (e: Element): boolean => JSON.stringify(e).includes('"sldNum"')
  const taken = takenOver(upload, rewrittenByOffice(upload.gave, { program: 'LibreOffice', renumbers: true, byHand: all(flattened, (path, tree) => (path.startsWith('ppt/slides/') ? within('p:spTree', (t) => ({ ...t, children: elementsOf(t).filter((e) => !isFoot(e)) }))(tree) : tree), onSlide('Round', shape('Oval 2', within('a:bodyPr', (e) => withAttributes(e, { tIns: '1080', bIns: '1080' }))))) }))
  expect(taken.kinds).toEqual([])
  expect(taken.after.words()[0]).toContain('Slide Number')
  expect(taken.said.notes.join(' ')).toMatch(/Slide Number.*left as it was.*space above and below/)
})
