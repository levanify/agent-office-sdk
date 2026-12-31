import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, shapesOn, writeDeck, type DeckReader } from '@office/deck'
import { at, child, checkPackage, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { asFile, TryDeck } from './try-deck.ts'

const source = 'Slide 1/Sample',
  target = 'Slide 2/Target'
function fixture() {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'addSlide', layout: 'Blank', where: 'end', notes: 'Target notes' },
    {
      edit: 'addShape',
      slide: 'Slide 1',
      name: 'Sample',
      kind: 'ellipse',
      text: 'Sample words',
      position: { x: 40, y: 20, width: 180, height: 65 },
      look: {
        fill: { from: '#663399', to: '#EEDFCA', angle: 45 },
        line: { width: 3, colour: '#8833CC', dash: 'dashed' },
        shadow: {},
        description: 'Source description',
      },
      textStyle: { bold: true, font: 'Arial', size: 21 },
      paragraphStyle: { align: 'right', spaceAfter: 4 },
    },
    {
      edit: 'addShape',
      slide: 'Slide 2',
      name: 'Target',
      kind: 'rect',
      text: 'Keep this',
      position: { x: 71, y: 80, width: 200, height: 70, rotation: 22 },
      look: { fill: '#111111', line: { colour: '#112233', width: 1 }, description: 'Target description' },
      textStyle: { italic: true },
    },
    { edit: 'setHyperlink', at: source, part: { find: 'Sample' }, to: 'https://example.com/sample' },
    { edit: 'setHyperlink', at: target, part: { find: 'Keep' }, to: 'https://example.com/target' },
  )
  return new TryDeck(saveSnapshot(readDeck(asFile(file.deck)).deck))
}
function shape(deck: DeckReader, index: number) {
  const item = shapesOn(deck.tree(deck.slides[index]?.path ?? ''))[0]
  if (!item) throw Error('Missing shape')
  return item
}
it('D08 transfers a gradient and effects onto a rotated rectangle without replacing its line or geometry [cap:SL-13] [cap:CMD-DECK-COPY-FORMAT]', () => {
  const file = fixture()
  const sample = shape(file.deck, 0),
    before = shape(file.deck, 1)
  const move = file.tries({ edit: 'copyFormat', source, targets: [target], attributes: ['fill', 'effects'] })
  expect(move).not.toHaveProperty('refused')
  if (isRefusal(move)) throw Error(move.message)
  expect(shape(file.deck, 0)).toEqual(sample)
  expect(shape(file.deck, 1).id).toEqual(before.id)
  for (const copy of ['full', 'clean'] as const) {
    const bytes = writeDeck(file.deck, { copy }).bytes
    expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
    const returned = readDeck(bytes).deck
    const result = shape(returned, 1)
    const targetBefore = shape(readDeck(writeDeck(fixture().deck, { copy }).bytes).deck, 1)
    expect(result.description).toBe('Target description')
    expect(textOf(child(result.element, 'p:txBody'))).toBe('Keep this')
    for (const key of ['a:ln', 'a:xfrm', 'a:prstGeom'])
      expect(at(result.element, 'p:spPr', key)).toEqual(at(targetBefore.element, 'p:spPr', key))
    for (const key of ['a:gradFill', 'a:effectLst']) {
      const expected = at(shape(returned, 0).element, 'p:spPr', key)
      expect(expected).toBeDefined()
      expect(at(result.element, 'p:spPr', key)).toEqual(expected)
    }
  }
  file.shared.takeBack(move)
  expect(shape(file.deck, 1)).toEqual(before)
})
it('D08 takes text and paragraph settings without moving hyperlink actions, words or the background [cap:SL-13] [cap:CMD-DECK-COPY-FORMAT]', () => {
  const file = fixture()
  const before = shape(file.deck, 1).element
  const changed = file.tries({ edit: 'copyFormat', source, targets: [target], attributes: ['text', 'paragraph'] })
  expect(changed).not.toHaveProperty('refused')
  const after = shape(file.deck, 1).element
  expect(child(after, 'p:spPr')).toEqual(child(before, 'p:spPr'))
  const body = child(after, 'p:txBody')
  expect(textOf(body)).toBe('Keep this')
  expect(at(body, 'a:p', 'a:pPr')?.attributes['algn']).toBe('r')
  const runs = [...everyElement(after)].filter((r) => r.name === 'a:r')
  expect(runs.map((r) => [textOf(r), child(r, 'a:rPr')?.attributes['b'], child(r, 'a:rPr')?.attributes['sz']])).toEqual(
    [
      ['Keep', '1', '2100'],
      [' this', '1', '2100'],
    ],
  )
  expect(runs.flatMap((r) => [...everyElement(r)].filter((e) => e.name === 'a:hlinkClick'))).toEqual(
    [...everyElement(before)].filter((e) => e.name === 'a:hlinkClick'),
  )
})
it('D08 inspects transferable formats without returning media paths or hyperlink targets [cap:SL-13] [cap:CMD-DECK-COPY-FORMAT]', () => {
  const file = fixture()
  const answer = read(file.deck, {
    what: 'object',
    place: 'Format of ' + source,
    limit: 1,
    after: undefined,
    role: 'viewer',
  })
  expect(answer).toMatchObject({ objects: [{ kind: 'format', place: source }] })
  if (isRefusal(answer)) throw Error(answer.message)
  const info = Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
    JSON.parse(answer.objects?.[0]?.text ?? 'null'),
  )
  expect(info).toMatchObject({
    attributes: ['fill', 'line', 'effects', 'text', 'paragraph'],
    fill: { kind: 'gradient', angle: 45 },
    line: { width: 3 },
  })
  expect(JSON.stringify(info)).not.toMatch(/https|ppt\/|r:id|Sample words/)
})
