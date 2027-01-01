import { isRefusal } from '@office/core'
import { notesOf, read, readDeck, saveSnapshot, writeDeck, type DeckReader } from '@office/deck'
import { at, child, checkPackage, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { asFile, filled, TryDeck } from './try-deck.ts'

const target = 'Slide 3/Oval 2'
function fixture() {
  const deck = filled()
  deck.does(
    { edit: 'setText', at: target, text: 'Teh 🦊 can see teh plan.' },
    { edit: 'setTextStyle', at: target, part: { find: 'Teh' }, style: { bold: true } },
    { edit: 'setNotes', slide: 'Slide 3', text: 'Teh private note' },
    { edit: 'setText', at: 'Slide 2/Table 2/B2', text: 'recieve updates' },
  )
  return new TryDeck(saveSnapshot(readDeck(asFile(deck.deck)).deck))
}
const correction = Schema.Struct({
  language: Schema.String,
  was: Schema.String,
  from: Schema.Finite,
  to: Schema.Finite,
  original: Schema.String,
  replacement: Schema.String,
})
function inspect(deck: DeckReader, place: string, after?: string) {
  const answer = read(deck, { what: 'object', role: 'editor', limit: 1, after, place })
  expect(answer).not.toHaveProperty('refused')
  if (isRefusal(answer)) throw Error(answer.message)
  const item = answer.objects?.[0]
  expect(item?.kind).toBe('proofing')
  return {
    id: item?.id,
    place: item?.place,
    next: answer.next,
    fix: Schema.decodeUnknownSync(correction)(JSON.parse(item?.text ?? 'null')),
  }
}
it('D07 pages through English spelling proposals in table cells and grouped text without exposing private notes [cap:SL-15] [cap:CMD-DECK-APPLY-PROOFING]', () => {
  const file = fixture()
  const place = 'Proofing en-US of Deck'
  const first = inspect(file.deck, place)
  expect(first).toMatchObject({
    place: 'Slide 2/Table 2/B2',
    next: '1',
    fix: { language: 'en-US', original: 'recieve', replacement: 'receive' },
  })
  const second = inspect(file.deck, place, first.next)
  expect(second).toMatchObject({
    place: target,
    next: '2',
    fix: { from: 0, to: 3, original: 'Teh', replacement: 'The' },
  })
  const last = inspect(file.deck, place, second.next)
  expect(last.id).toEqual(second.id)
  expect(last.next).toBeUndefined()
  expect(last.fix).toMatchObject({ was: second.fix.was, from: 15, to: 18, original: 'teh', replacement: 'the' })
})
it('D07 applies a single proposed correction to a grouped shape without altering its position, chart or speaker notes [cap:SL-15] [cap:CMD-DECK-APPLY-PROOFING]', () => {
  const file = fixture()
  const before = file.save()
  const { id, fix } = inspect(file.deck, 'Proofing en-US of Slide 3')
  const { language, was, from, to, replacement } = fix
  const move = { edit: 'applyProofing', at: id, language, was, fixes: [{ from, to, replacement }] }
  const shape = (deck: TryDeck) => deck.shapes(3).find((s) => s.name === 'Oval 2')?.element
  const pos = at(shape(file), 'p:spPr', 'a:xfrm')
  const result = file.does(move)
  expect(at(shape(file), 'p:spPr', 'a:xfrm')).toEqual(pos)
  const body = child(shape(file), 'p:txBody')
  expect(textOf(body)).toBe('The 🦊 can see teh plan.')
  expect(at(body, 'a:p', 'a:r', 'a:rPr')?.attributes['b']).toBe('1')
  const after = file.save()
  expect(file.tries(move)).toMatchObject({ refused: 'changed_since' })
  expect(file.save()).toEqual(after)
  for (const copy of ['full', 'clean'] as const) {
    const saved = (deck: TryDeck) => OfficePackage.open(writeDeck(deck.deck, { copy }).bytes)
    const original = saved(new TryDeck(before)),
      changed = saved(file)
    const charts = original.paths.filter((p) => p.startsWith('ppt/charts/') && p.endsWith('.xml'))
    expect(charts.length).toBeGreaterThan(0)
    for (const name of charts) expect(changed.bytes(name)).toEqual(original.bytes(name))
    expect(checkPackage(changed)).toEqual([])
    const back = new TryDeck(saveSnapshot(readDeck(changed.save()).deck))
    expect(notesOf(back.deck, back.deck.slides[2]?.path ?? '')).toEqual(
      copy === 'full' ? 'Teh private note' : notesOf(readDeck(original.save()).deck, back.deck.slides[2]?.path ?? ''),
    )
    const item = shape(back)
    if (!item) throw Error('Missing corrected shape')
    expect([...everyElement(item)].some((e) => e.name === 'a:t' && textOf(e) === 'The')).toBe(true)
  }
  file.shared.takeBack(result)
  expect(file.save()).toEqual(before)
  file.shared.replay(result)
  expect(file.save()).toEqual(after)
})
it('D07 accepts a supplied correction only against the matching text snapshot [cap:SL-15] [cap:CMD-DECK-APPLY-PROOFING]', () => {
  const file = filled()
  const fix = {
    edit: 'applyProofing',
    at: 'Slide 1/Content Placeholder 2',
    language: 'en-US',
    was: '6b813ed750fc76851668efaec5df7c0c',
    fixes: [{ from: 0, to: 5, replacement: 'Opening' }],
  }
  expect(file.tries(fix)).not.toHaveProperty('refused')
  expect(textOf(file.shapes(1).find((s) => s.name === 'Content Placeholder 2')?.element)).toContain('Opening point')
  expect(file.tries(fix)).toMatchObject({ refused: 'changed_since' })
})
