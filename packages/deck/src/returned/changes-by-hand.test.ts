import { expect, test } from 'vitest'
import { elementsOf, withAttributes, type Element } from '@office/ooxml'
import { notesOf } from '../model/notes.ts'
import { shapesOn, type ShapeView } from '../model/shapes.ts'
import { bodyText } from '../model/text-body.ts'
import { textBodyOf } from '../model/shapes.ts'
import { addedToSlide, all, onMain, onSlide, part, renamed, said, shape, textBox, within } from './by-hand.ts'
import { givenFrom, uploadsOf, type LiveDeck, type Taken } from './made-upload.ts'
import { rewrittenByOffice, type ByHand } from './rewritten-by-office.ts'
import { deck } from '../public.ts'

const { liveDeck, madeDeck, takenOver } = uploadsOf(deck)
const changed = (byHand: ByHand, upload = madeDeck(), renumbers = false): Taken => takenOver(upload, rewrittenByOffice(upload.gave, { byHand, renumbers }))
const shapesOf = (live: LiveDeck, slide: number): readonly ShapeView[] => { const entry = live.deck.slides[slide - 1]; return entry === undefined ? [] : shapesOn(live.deck.tree(entry.path)) }
const textOf = (live: LiveDeck, slide: number, name: string): string | undefined => { const found = shapesOf(live, slide).find((s) => s.name === name); return found === undefined ? undefined : bodyText(textBodyOf(found.shown)) }
const nothingElse = { asks: [], twins: [], notes: [] }

test.each([false, true])('F11 one word in one paragraph gives one edit and the other runs keep their look (other shape numbers: %s)', (renumbers) => {
  const upload = givenFrom(liveDeck().does({ edit: 'setTextStyle', at: 'Slide 1/Content Placeholder 2', part: { find: 'First' }, style: { bold: true } }))
  const taken = changed(onSlide('First point', shape('Content Placeholder 2', said('Second point', 'Second thought'))), upload, renumbers)
  expect(taken.said).toMatchObject(nothingElse)
  expect(taken.kinds).toEqual(['setText'])
  expect(textOf(taken.after, 1, 'Content Placeholder 2')).toBe('First point\nSecond thought')
  expect(JSON.stringify(shapesOf(taken.after, 1)[1]?.element)).toContain('"b":"1"')
})
test.each([false, true])('F11 two shapes that changed are two edits (other shape numbers: %s)', (renumbers) => {
  const taken = changed(onSlide('Round', (tree) => shape('Oval 2', said('Round', 'Rounder'))(shape('TextBox 4', said('of 60', 'of 61'))(tree))), madeDeck(), renumbers)
  expect(taken.said).toMatchObject(nothingElse)
  expect(taken.kinds).toEqual(['setText', 'setText'])
})
test('F11 the cells of a table are taken over one by one', () => {
  const taken = changed(onSlide('What we own', shape('Table 2', (t) => said('120', '125')(said('90', '95')(t)))))
  expect(taken.said).toMatchObject(nothingElse)
  expect(taken.kinds).toEqual(['setTableCells', 'setTableCells'])
})
const rowOf = (...texts: readonly string[]): Element => part('a:tr', { h: '370840' }, ...texts.map((t) => part('a:tc', {}, part('a:txBody', {}, part('a:bodyPr'), part('a:lstStyle'), part('a:p', {}, part('a:r', {}, part('a:rPr', { lang: 'en-GB' }), part('a:t', {}, t)))), part('a:tcPr'))))
test('F11 a row that was added in the middle of a table, with a cell changed below it', () => {
  const taken = changed(onSlide('What we own', shape('Table 2', (t) => said('140', '141')(within('a:tbl', (table) => ({ ...table, children: [...table.children.slice(0, 4), rowOf('2026b', '130', '85'), ...table.children.slice(4)] }))(t)))))
  expect(taken.said).toMatchObject(nothingElse)
  expect(taken.kinds).toEqual(['setTableLayout', 'setTableCells'])
})
test('F11 a column that was removed and a row that moved', () => {
  const taken = changed(onSlide('What we own', shape('Table 2', within('a:tbl', (table) => {
    const rows = elementsOf(table).filter((e) => e.name === 'a:tr').map((r) => ({ ...r, children: r.children.filter((_, i) => i !== 1) })), [first, second, third] = rows, others = elementsOf(table).filter((e) => e.name !== 'a:tr').map((e) => (e.name === 'a:tblGrid' ? { ...e, children: e.children.filter((_, i) => i !== 1) } : e))
    return { ...table, children: [...others, ...[first, third, second].flatMap((r) => (r === undefined ? [] : [r]))] }
  }))))
  expect(taken.said).toMatchObject(nothingElse)
  expect(taken.kinds).toEqual(['setTableLayout'])
})
const movedTo = (x: string, y: string) => within('a:off', (e) => withAttributes(e, { x, y }))
test.each([false, true])('F11 position, fill and line of a shape (other shape numbers: %s)', (renumbers) => {
  const look = within('p:spPr', (e) => ({ ...e, children: [...e.children, part('a:solidFill', {}, part('a:srgbClr', { val: 'FF8800' })), part('a:ln', { w: '38100' }, part('a:solidFill', {}, part('a:schemeClr', { val: 'accent2' })))] }))
  const taken = changed(onSlide('Round', shape('Oval 2', (e) => look(movedTo('1500000', '1600000')(e)))), madeDeck(), renumbers)
  expect(taken.said).toMatchObject(nothingElse)
  expect(taken.kinds).toEqual(['setPosition', 'setShapeStyle'])
})
test.each([false, true])('F11 a shape added, a shape removed, and the order of the others turned around (other shape numbers: %s)', (renumbers) => {
  const taken = changed(onSlide('Round', (tree) => within('p:spTree', (t) => ({ ...t, children: [...t.children.slice(0, 2), ...t.children.slice(2).reverse()] }))(addedToSlide(textBox('TextBox 40', '40', 'Written in Office'))(shape('Rectangle 3', () => [])(tree)))), madeDeck(), renumbers)
  expect(taken.said).toMatchObject(nothingElse)
  expect(new Set(taken.kinds)).toEqual(new Set(['addShape', 'deleteShapes', 'arrangeShapes']))
  expect(shapesOf(taken.after, 3).map((s) => s.name)).toEqual(['TextBox 40', 'Chart 5', 'TextBox 4', 'Oval 2', 'Title 1'])
})
test('F11 a duplicated shape is a new shape and the first one stays the same', () => {
  const taken = changed(onSlide('Round', shape('Oval 2', (e) => [e, movedTo('4000000', '1000000')(renamed('Oval 41', '41')(e))])))
  expect(taken.said).toMatchObject(nothingElse)
  expect(taken.kinds).toEqual(['addShape'])
})
test('F11 a shape added inside a group, and grouping two shapes', () => {
  const live = liveDeck().does({ edit: 'groupShapes', shapes: ['Slide 3/Oval 2', 'Slide 3/Rectangle 3'], group: true }), upload = givenFrom(live), group = shapesOf(live, 3).find((s) => s.kind === 'group')?.name ?? ''
  const inside = changed(onSlide('Round', shape(group, (g) => ({ ...g, children: [...g.children, textBox('TextBox 42', '42', 'Inside')] }))), upload)
  expect(inside.said).toMatchObject(nothingElse)
  expect(inside.kinds).toEqual(['addShape'])
  const grouped = changed(onSlide('Round', within('p:spTree', (t) => {
    const isOne = (e: Element): boolean => ['Oval 2', 'Rectangle 3'].some((n) => JSON.stringify(e).includes(`"name":"${n}"`)), one = elementsOf(t).filter(isOne), box = part('a:xfrm', {}, part('a:off', { x: '762000', y: '3810000' }), part('a:ext', { cx: '3810000', cy: '762000' }), part('a:chOff', { x: '762000', y: '3810000' }), part('a:chExt', { cx: '3810000', cy: '762000' }))
    return { ...t, children: [...elementsOf(t).filter((e) => !isOne(e)), part('p:grpSp', {}, part('p:nvGrpSpPr', {}, part('p:cNvPr', { id: '43', name: 'Group 42' }), part('p:cNvGrpSpPr'), part('p:nvPr')), part('p:grpSpPr', {}, box), ...one)] }
  })))
  expect(grouped.said).toMatchObject(nothingElse)
  expect(shapesOf(grouped.after, 3).filter((s) => s.seat.group !== undefined).map((s) => s.name)).toEqual(['Oval 2', 'Rectangle 3'])
  expect(shapesOf(grouped.after, 3).map((s) => s.id)).toEqual(expect.arrayContaining(shapesOf(liveDeck(), 3).map((s) => s.id)))
})
const slideList = (change: (ids: readonly Element[]) => readonly Element[]): ByHand => onMain(within('p:sldIdLst', (list) => ({ ...list, children: change(elementsOf(list)) })))
test.each([false, true])('F11 slides that were moved and removed (other shape numbers: %s)', (renumbers) => {
  const moved = changed(slideList(([a, b, c]) => [c, a, b].flatMap((x) => (x === undefined ? [] : [x]))), madeDeck(), renumbers), gone = changed(slideList(([a, , c]) => [a, c].flatMap((x) => (x === undefined ? [] : [x]))), madeDeck(), renumbers)
  expect(moved.said).toMatchObject(nothingElse)
  expect(moved.kinds).toEqual(['moveSlides'])
  expect(gone.said).toMatchObject(nothingElse)
  expect(gone.kinds).toEqual(['deleteSlides'])
})
test('F11 hiding a slide, a background, notes and the title of the file', () => {
  const back = within('p:cSld', (e) => ({ ...e, children: [part('p:bg', {}, part('p:bgPr', {}, part('a:solidFill', {}, part('a:srgbClr', { val: '102030' })), part('a:effectLst'))), ...e.children] }))
  const taken = changed(all(onSlide('What we own', (tree) => withAttributes(back(tree), { show: '0' })), (path, tree) => (path.startsWith('ppt/notesSlides/') ? said('slowly', 'quickly')(tree) : path === 'docProps/core.xml' ? within('dc:title', (t) => ({ ...t, children: ['Another title'] }))(tree) : tree)))
  expect(taken.said).toMatchObject(nothingElse)
  expect([...taken.kinds].sort()).toEqual(['rename', 'setBackground', 'setNotes', 'setSlide'])
  expect(notesOf(taken.after.deck, taken.after.deck.slides[0]?.path ?? '')).toBe('Say this quickly')
  expect(taken.after.deck.title).toBe('Another title')
})
test('F11 transitions and animations are taken over as one piece', () => {
  const taken = changed(onSlide('What we own', (tree) => ({ ...tree, children: [...tree.children, part('p:transition', { spd: 'med' }, part('p:fade')), part('p:timing', {}, part('p:tnLst', {}, part('p:par', {}, part('p:cTn', { id: '1', dur: 'indefinite', restart: 'never', nodeType: 'tmRoot' }, part('p:childTnLst', {}, part('p:seq', {}, part('p:cTn', { id: '2', nodeType: 'mainSeq' }, part('p:childTnLst', {}, part('p:par', {}, part('p:cTn', { id: '3', presetID: '10', presetClass: 'entr' }, part('p:childTnLst', {}, part('p:animEffect', {}, part('p:cBhvr', {}, part('p:cTn', { id: '4', dur: '500' }), part('p:tgtEl', {}, part('p:spTgt', { spid: '2' })))))))))))))))] })))
  expect(taken.said).toMatchObject(nothingElse)
  expect(taken.kinds).toEqual(['putBack', 'putBack'])
})
test('F11 the colours of the theme are taken over as one piece', () => {
  const taken = changed((path, tree) => (path === 'ppt/theme/theme1.xml' ? within('a:accent1', (e) => ({ ...e, children: [part('a:srgbClr', { val: 'AA1122' })] }))(tree) : tree))
  expect(taken.said).toMatchObject(nothingElse)
  expect(taken.kinds).toEqual(['putBack'])
})
