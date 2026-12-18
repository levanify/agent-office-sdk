import { expect, test } from 'vitest'
import { isRefusal } from '@office/core'
import { elementsOf, withAttributes, type Element } from '@office/ooxml'
import { emptyDeck } from '../file/empty-deck.ts'
import { notesOf } from '../model/notes.ts'
import { addedToSlide, all, onMain, onSlide, part, renamed, said, shape, textBox, textIn, within } from './by-hand.ts'
import { cameBack } from './came-back.ts'
import { givenFrom, uploadsOf, type Taken, type Upload } from './made-upload.ts'
import { rewrittenByOffice, type ByHand } from './rewritten-by-office.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { deck } from '../public.ts'

const { opened, liveDeck, madeDeck, takenOver } = uploadsOf(deck)
const changed = (byHand: ByHand, upload: Upload = madeDeck(), renumbers = false, settles = true): Taken => takenOver(upload, rewrittenByOffice(upload.gave, { byHand, renumbers }), settles)
const slideList = (change: (ids: readonly Element[]) => readonly Element[]): ByHand => onMain(within('p:sldIdLst', (list) => ({ ...list, children: change(elementsOf(list)) })))
const empty = (): Upload => givenFrom(opened(saveSnapshot(emptyDeck('Empty'))))

test('F11 an empty file that comes back is empty, and one slide written in it is a new slide', () => {
  const upload = empty(), same = changed((_, tree) => tree, upload)
  expect(same.said).toEqual({ edits: [], asks: [], twins: [], notes: [] })
  const written = givenFrom(liveDeck()), came = rewrittenByOffice(written.gave), taken = takenOver({ ...upload }, came, false)
  expect(taken.after.deck.slides).toHaveLength(3)
  expect(taken.after.words()).toEqual(liveDeck().words())
  expect(notesOf(taken.after.deck, taken.after.deck.slides[0]?.path ?? '')).toBe('Say this slowly')
})
test('F11 when every slide was deleted in Office, every slide is deleted here', () => {
  const taken = changed(slideList(() => []))
  expect(taken.after.deck.slides).toEqual([])
  expect(taken.said.notes).toEqual([])
})
test('F11 when everything on a slide was deleted in Office, the slide stays and is empty', () => {
  const taken = changed(onSlide('Round', within('p:spTree', (t) => ({ ...t, children: t.children.slice(0, 2) }))))
  expect(new Set(taken.kinds)).toEqual(new Set(['deleteShapes']))
  expect(taken.after.words()[2]).toBe('')
})
test.each([false, true])('F11 a shape that moved, changed its words and went to the back is still the same shape (other shape numbers: %s)', (renumbers) => {
  const upload = givenFrom(liveDeck().does({ edit: 'addComment', at: 'Slide 3/Oval 2', text: 'Is this right?' }))
  const taken = changed(onSlide('Round', within('p:spTree', (t) => {
    const oval = elementsOf(t).find((e) => textIn(e) === 'Round'), rest = t.children.filter((e) => e !== oval)
    return oval === undefined ? t : { ...t, children: [...rest.slice(0, 2), within('a:off', (e) => withAttributes(e, { x: '1800000', y: '900000' }))(said('Round', 'Round and round')(oval)), ...rest.slice(2)] }
  })), upload, renumbers)
  expect([...taken.kinds].sort()).toEqual(['arrangeShapes', 'setPosition', 'setText'])
  expect(taken.after.deck.margin.comments.map((c) => taken.after.deck.addressOf(c.at))).toEqual(['Slide 3/Oval 2'])
})
test('F11 the same text twice: the second of two equal paragraphs changes, and only that one', () => {
  const upload = givenFrom(liveDeck().does({ edit: 'setText', at: 'Slide 1/Content Placeholder 2', text: 'Same line\nSame line\nLast line' }))
  let met = 0
  const taken = changed(onSlide('Same line', shape('Content Placeholder 2', within('a:p', (p) => (textIn(p) === 'Same line' && ++met === 2 ? said('Same line', 'Same line, more')(p) : p)))), upload)
  expect(taken.kinds).toEqual(['setText'])
  expect(textIn(taken.after.deck.tree(taken.after.deck.slides[0]?.path ?? '') ?? part('none'))).toContain('Same lineSame line, moreLast line')
})
test('F11 a slide that was duplicated in Office is a new slide with a chart of its own, and its linked number has a link of its own', () => {
  const before = liveDeck().does({ edit: 'linkTo', at: 'Slide 3/Oval 2', part: { find: 'Round' }, artifact: 'a_1', address: 'Model!C12' }), upload = givenFrom(before), theirs = opened(before.save(), 'q').does({ edit: 'duplicateSlide', slide: 'Slide 3' }), taken = takenOver(upload, rewrittenByOffice(givenFrom(theirs).gave), false)
  expect(taken.after.deck.slides).toHaveLength(4)
  const charts = taken.after.deck.slides.slice(2).map((s) => JSON.stringify(taken.after.deck.tree(s.path)).match(/ppt\/charts\/[^"|]+/)?.[0]), { links } = taken.after.deck.margin
  expect(charts[0]).toBeDefined()
  expect(new Set(charts).size).toBe(2)
  expect(links.map((l) => taken.after.deck.addressOf(l.at)?.split('/')[0])).toEqual(['Slide 3', 'Slide 4'])
  expect(new Set(links.map((l) => l.id)).size).toBe(2)
})
test('F11 sections that were made in Office are made here', () => {
  const taken = changed(onMain((main) => {
    const ids = elementsOf(main).flatMap((e) => (e.name === 'p:sldIdLst' ? elementsOf(e).map((s) => s.attributes['id'] ?? '') : [])), list = (name: string, id: string, slides: readonly string[]): Element => part('p14:section', { name, id }, part('p14:sldIdLst', {}, ...slides.map((s) => part('p14:sldId', { id: s }))))
    const sections = part('p14:sectionLst', { 'xmlns:p14': 'http://schemas.microsoft.com/office/powerpoint/2010/main' }, list('Opening', '{11111111-2222-4333-8444-555555555555}', ids.slice(0, 1)), list('Rest', '{11111111-2222-4333-8444-666666666666}', ids.slice(1)))
    return { ...main, children: [...main.children.filter((c) => typeof c === 'string' || c.name !== 'p:extLst'), part('p:extLst', {}, part('p:ext', { uri: '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}' }, sections))] }
  }))
  expect(taken.after.deck.sections.map((s) => s.name)).toEqual(['Opening', 'Rest'])
  expect(taken.said.notes).toEqual([])
})
test('F11 a change on a clean copy goes to the right place and leaves alone what the copy did not have', () => {
  const live = liveDeck().does({ edit: 'addComment', at: 'Slide 1/Title 1', text: 'Really?' }, { edit: 'setSlide', slide: 'Slide 2', hidden: true }), upload = givenFrom(live, 'clean')
  const taken = changed(all(onSlide('First point', shape('Title 1', said('Revenue', 'Turnover'))), onSlide('Round', shape('Oval 2', said('Round', 'Oval')))), upload)
  expect(taken.kinds).toEqual(['setText', 'setText'])
  expect(taken.after.deck.slides).toHaveLength(3)
  expect(taken.after.deck.margin.comments).toHaveLength(1)
  expect(notesOf(taken.after.deck, taken.after.deck.slides[0]?.path ?? '')).toBe('Say this slowly')
})
test('F11 comments of PowerPoint, removed layouts and macros are said in notes and not dropped in silence', () => {
  const taken = changed((path, tree) => (path === 'ppt/presentation.xml' ? { ...tree, children: [...tree.children, part('p:custShowLst', {}, part('p:custShow', { name: 'Short', id: '0' }, part('p:sldLst')))] } : tree), madeDeck(), false, false)
  expect(taken.said.notes.join(' ')).toMatch(/custom show/)
})
test('F11 a file that cannot be read is refused in plain words', () => {
  const upload = madeDeck(), bad = cameBack({ ...upload, came: new Uint8Array([1, 2, 3]), name: 'Plan.pptx', now: '2026-12-19T10:00:00.000Z', ids: { next: () => 'x' } })
  expect(isRefusal(bad)).toBe(true)
})
test('F11 a very large deck of 200 slides is compared within a few seconds, and one changed slide is one edit', () => {
  const live = opened()
  for (let at = 0; at < 200; at += 50) live.does(...Array.from({ length: 50 }, (_, n) => ({ edit: 'addSlide', layout: 'Title and Content', title: `Slide about ${at + n}`, texts: [Array.from({ length: 12 }, (_x, i) => `Point ${i} of ${at + n} with some words in it`).join('\n')] })))
  const upload = givenFrom(live), came = rewrittenByOffice(upload.gave, { renumbers: true, byHand: onSlide('Slide about 150', shape('Title 1', said('about 150', 'about nothing'))) }), start = performance.now()
  const result = cameBack({ ...upload, came, name: 'Large.pptx', now: '2026-12-19T10:00:00.000Z', ids: { next: () => 'n' } })
  expect(performance.now() - start).toBeLessThan(10_000)
  expect(isRefusal(result) ? result : result.edits.map((e) => e.edit)).toEqual(['setText'])
}, 60_000)
test('F11 a new box on a new slide, and a box that was renamed', () => {
  const taken = changed(all(onSlide('Round', shape('TextBox 4', renamed('My note', '5'))), onSlide('First point', addedToSlide(textBox('TextBox 60', '60', 'Extra')))))
  expect(taken.kinds).toEqual(['addShape', 'putBack'])
})
