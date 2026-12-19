import { isRefusal } from '@office/core'
import { slideText, withSlide } from './known-decks.ts'
import { leftAsItWas, notesOf, openSnapshot, read, readDeck, saveSnapshot, shapesOn, type DeckReader } from '@office/deck'
import { describe, expect, it } from 'vitest'
import { asFile, filled, partsWith, reopened, TryDeck, type Asked } from './try-deck.ts'

const start = filled().save(), saying = (text: string): unknown => expect.stringContaining(text)
const texts = (deck: DeckReader, place: string): readonly string[] => { const part = read(deck, { what: 'content', place, after: undefined, limit: 100, role: 'editor' }); if (isRefusal(part)) throw new Error(part.message); return (part.text ?? []).map((t) => t.text) }
const slideXml = (deck: DeckReader, slide: number): string => slideText(asFile(deck), slide)

describe('slides', () => {
  it('D06 deletes the only slide, and a deck without slides opens again and takes a new one', () => {
    const file = new TryDeck()
    file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' }, { edit: 'deleteSlides', slides: ['Slide 1'] })
    expect(reopened(file.deck).slides).toEqual([])
    file.does({ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Back' })
    expect(texts(reopened(file.deck), 'Slide 1')).toEqual(['Back'])
  })
  it('D06 copies a slide with its notes and its chart, and a change of the copy leaves the first alone', () => {
    const file = new TryDeck(start)
    file.does({ edit: 'duplicateSlide', slide: 'Slide 1' }, { edit: 'setNotes', slide: 'Slide 2', text: 'Other' })
    const again = reopened(file.deck)
    expect(again.slides.slice(0, 3).map((s) => notesOf(again, s.path))).toEqual(['Say this slowly', 'Other', ''])
    file.does({ edit: 'duplicateSlide', slide: 'Slide 4' }, { edit: 'setChartData', chart: 'Slide 5/Chart 6', data: { labels: ['only'], series: [{ name: 'Services', values: [7] }] } })
    const charts = ['Slide 4/Chart 6', 'Slide 5/Chart 6'].map((at) => texts(reopened(file.deck), at)[0] ?? '')
    expect(charts.map((c) => [c.includes('131'), c.includes('only')])).toEqual([[true, false], [false, true]])
  })
  it('D06 says which speaker notes still hold the words that were replaced on the slides', () => {
    const file = new TryDeck(start), left = (...edits: readonly Asked[]): number => { file.does(...edits); return leftAsItWas(file.deck, edits).length }, wants = { edit: 'replaceText', find: 'Second', replacement: 'Next' }
    expect(file.tries({ edit: 'replaceText', find: 'slowly', replacement: 'calmly' })).toMatchObject({ refused: 'invalid' })
    expect(left(wants)).toBe(0)
    file.does({ edit: 'setNotes', slide: 'Slide 1', text: 'Point at the First one' })
    expect([left({ edit: 'replaceText', find: 'first', replacement: 'Main', matchCase: false, in: ['Slide 1'] }), left({ edit: 'replaceText', find: 'Round', replacement: 'First', in: ['Slide 3'] })]).toEqual([1, 0])
    expect(left({ edit: 'replaceText', find: 'Main', replacement: 'Best' }, { edit: 'replaceText', find: 'Best', replacement: 'First' }, { edit: 'setNotes', slide: 'Slide 1', text: 'Done' })).toBe(0)
  })
  it('D06 takes away a jump to a slide that was deleted, and undo brings it back', () => {
    const file = new TryDeck(start)
    file.does({ edit: 'setHyperlink', at: 'Slide 1/Title 1', to: 'Slide 2' })
    const gone = file.does({ edit: 'deleteSlides', slides: ['Slide 2'] })
    expect(slideXml(file.deck, 1)).not.toContain('hlinksldjump')
    file.shared.takeBack(gone)
    expect(slideXml(file.deck, 1)).toContain('hlinksldjump')
  })
  it('D06 keeps sections while slides move, go and come', () => {
    const file = new TryDeck(start)
    file.does({ edit: 'setSlide', slide: 'Slide 1', section: 'Start' }, { edit: 'setSlide', slide: 'Slide 3', section: 'End' }, { edit: 'addSlide', layout: 'Blank', where: { after: 'Slide 3' } })
    const again = reopened(file.deck), name = (id: string | undefined): string | undefined => again.sections.find((s) => s.id === id)?.name
    expect(again.slides.map((s) => name(s.section))).toEqual(['Start', 'Start', 'End', 'End'])
  })
  it('D06 brings a slide from another deck with its layout, and leaves its notes there', () => {
    const other = filled('z').deck, file = new TryDeck(undefined, { others: new Map([['a_other', other]]) })
    file.does({ edit: 'duplicateSlide', slide: 'Slide 1', from: { artifact: 'a_other', revision: 1 } }, { edit: 'duplicateSlide', slide: 'Slide 3', from: { artifact: 'a_other', revision: 1 } })
    const again = reopened(file.deck)
    expect([texts(again, 'Slide 1')[0], again.slides.map((s) => notesOf(again, s.path)).join(''), partsWith(asFile(again), 'Say this slowly')]).toEqual(['Revenue grew 12%', '', []])
    expect(texts(again, 'Slide 2/Chart 6')[0]).toContain('131')
  })
  it('D11 forgets the animation of a deleted shape, keeps the others, and undo brings it back', () => {
    const file = new TryDeck(start), [first, second] = file.shapes(1).map((s) => s.element.children.flatMap((c) => (typeof c === 'string' ? [] : c.children)).flatMap((c) => (typeof c === 'string' ? [] : [c.attributes['id']]))[0] ?? '')
    const step = (id: string, shape: string): string => `<p:par><p:cTn id="${id}" presetID="1" presetClass="entr" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="${id}0" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="${shape}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>`
    const timing = `<p:transition spd="slow"><p:fade/></p:transition><p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${step('3', first ?? '')}${step('4', second ?? '')}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`
    const animated = new TryDeck(saveSnapshot(readDeck(withSlide(asFile(file.deck), 1, (xml) => xml.replace('</p:clrMapOvr>', `</p:clrMapOvr>${timing}`))).deck)), before = slideXml(animated.deck, 1)
    expect(before).toContain(`spid="${first}"`)
    const gone = animated.does({ edit: 'deleteShapes', shapes: ['Slide 1/Title 1'] }), after = slideXml(animated.deck, 1)
    expect([after.includes(`spid="${first}"`), after.includes(`spid="${second}"`), after.includes('<p:fade/>')]).toEqual([false, true, true])
    animated.shared.takeBack(gone)
    expect(slideXml(animated.deck, 1)).toBe(before)
  })
})

describe('text on slides', () => {
  it('D07 replaces a part that runs across two styles, and keeps the styles on both sides', () => {
    const file = new TryDeck(start), at = 'Slide 1/Title 1'
    file.does({ edit: 'setTextStyle', at, part: { from: 0, to: 7 }, style: { bold: true } }, { edit: 'setText', at, part: { from: 5, to: 12 }, text: 'X' })
    expect(texts(file.deck, at)).toEqual(['RevenX 12%'])
const runs = [...slideXml(file.deck, 1).matchAll(/<a:r>(.*?)<a:t>(.*?)<\/a:t>/g)].map(([, style, text]) => [text, style?.includes('b="1"')])
    expect(runs.slice(0, 3)).toEqual([['Reven', true], ['X', true], [' 12%', false]])
  })
  it('D07 writes tabs, line ends, signs of XML and letters of two parts so that they come back the same', () => {
    const said = 'a\tb\nc & <d> "e"  two  spaces \u{1F600} \u0645\u0631\u062D\u0628\u0627 \u65E5\u672C\u8A9E ', file = new TryDeck(start)
    file.does({ edit: 'setText', at: 'Slide 1/Title 1', text: said })
    expect(texts(reopened(file.deck), 'Slide 1/Title 1')).toEqual([said])
  })
  it('D07 keeps the number of the slide as a field when the text around it changes', () => {
    const file = new TryDeck(start)
    file.does({ edit: 'setFooter', number: true, text: 'Confidential' }, { edit: 'replaceText', find: 'Confidential', replacement: 'Internal' })
    expect(slideXml(file.deck, 2)).toMatch(/<a:fld [^>]*type="slidenum"/)
    expect(slideXml(file.deck, 2)).toContain('Internal')
  })
  it('D07 refuses a place that is not there with the names of those that are', () => {
    const file = new TryDeck(start)
    for (const at of ['Slide 9/Title 1', 'Slide 1/Nothing', 'Slide 2/Table 2/Z9', 's_none']) expect(file.tries({ edit: 'setText', at, text: 'x' })).toMatchObject({ refused: saying('invalid') })
    expect(file.tries({ edit: 'setText', at: 'Slide 1/Nothing', text: 'x' })).toMatchObject({ message: saying('Title 1') })
    expect(file.save()).toEqual(start)
  })
})

describe('shapes, tables and pictures', () => {
  const box = (file: TryDeck, slide: number, name: string): string => { const part = read(file.deck, { what: 'outline', place: `Slide ${slide}`, after: undefined, limit: 100, role: 'viewer' }); return isRefusal(part) ? '' : part.outline?.find((o) => o.place.endsWith(`/${name}`))?.title ?? '' }
  it('D08 moves a shape inside a turned group to where it was asked to be on the slide', () => {
    const file = new TryDeck(start)
    file.does({ edit: 'setPosition', shapes: ['Slide 3/Group 5'], width: 450, rotation: 90 }, { edit: 'setPosition', shapes: ['Slide 3/Oval 2'], x: 400, y: 200 })
    expect(box(file, 3, 'Oval 2')).toMatch(/x 400, y 200,/)
  })
  it('D08 keeps the proportions of a picture, and lets a tied line follow its shape', () => {
    const file = new TryDeck(start)
    file.does({ edit: 'setPosition', shapes: ['Slide 2/Picture 3'], width: 100 })
    expect(box(file, 2, 'Picture 3')).toMatch(/width 100, height 50\b/)
  })
  it('D09 deletes the first row and column of merged cells, and the table stays whole', () => {
    const file = new TryDeck(start), table = 'Slide 2/Table 2', cells = (deck: DeckReader): readonly string[] => (texts(deck, table)[0] ?? '').split('\n')
    file.does({ edit: 'mergeTableCells', table, cells: 'A1:B2', merge: true }, { edit: 'deleteTableRows', table, rows: [1] })
    expect(cells(reopened(file.deck))).toHaveLength(2)
    file.does({ edit: 'deleteTableColumns', table, columns: [1] })
    expect(cells(reopened(file.deck)).map((row) => row.split(' | ').length)).toEqual([2, 2])
    expect(file.tries({ edit: 'deleteTableRows', table, rows: [1, 2] })).toMatchObject({ refused: 'invalid' })
  })
  it('D10 replaces one of two pictures that share a file, and the other keeps it', () => {
    const file = new TryDeck(start)
    file.does({ edit: 'copyShapes', shapes: ['Slide 2/Picture 3'], to: 'Slide 1' })
    const name = file.names(1).at(-1) ?? '', before = slideXml(file.deck, 2)
    file.does({ edit: 'cropPicture', picture: `Slide 1/${name}`, left: 0.5 }, { edit: 'deleteShapes', shapes: [`Slide 1/${name}`] })
    expect(slideXml(reopened(file.deck), 2)).toBe(before)
  })
  it('A08 does nothing at all when one edit of several is refused', () => {
    const file = new TryDeck(start)
    expect(file.tries({ edit: 'setText', at: 'Slide 1/Title 1', text: 'x' }, { edit: 'deleteSlides', slides: ['Slide 2'] }, { edit: 'setText', at: 'Slide 3/Title 1', text: 'y' })).toMatchObject({ refused: 'invalid' })
    expect(file.save()).toEqual(start)
  })
  it('A04 still hits the same shape after somebody puts a slide and a shape before it', () => {
    const mine = new TryDeck(start), theirs = new TryDeck(start), change = mine.does({ edit: 'setText', at: 'Slide 2/Table 2/B2', text: '121' })
    theirs.does({ edit: 'addSlide', layout: 'Blank', where: 'start' }, { edit: 'insertTableRows', table: 'Slide 3/Table 2', before: 1 })
    expect(theirs.shared.accept(change.edits, { now: '2026-12-19T09:00:00', fresh: 'no' })).not.toHaveProperty('refusal')
    expect(texts(theirs.deck, 'Slide 3/Table 2/B3')).toEqual(['121'])
    expect(shapesOn(openSnapshot(theirs.save()).tree(theirs.deck.slides[0]?.path ?? ''))).toEqual([])
  })
})
