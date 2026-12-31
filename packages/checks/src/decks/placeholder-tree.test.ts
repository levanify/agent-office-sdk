import { read, readDeck, type DeckReader } from '@office/deck'
import { at } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { TryDeck, asFile } from './try-deck.ts'

const position = Schema.Struct({ x: Schema.Finite, y: Schema.Finite, width: Schema.Finite, height: Schema.Finite })
const slot = Schema.Struct({
  id: Schema.Finite,
  index: Schema.Finite,
  type: Schema.String,
  local: Schema.Boolean,
  position: Schema.optional(position),
})
const design = Schema.Struct({
  id: Schema.Finite,
  name: Schema.String,
  master: Schema.Struct({ id: Schema.Finite, placeholders: Schema.Array(slot) }),
  placeholders: Schema.Array(slot),
  slides: Schema.Array(
    Schema.Struct({
      slide: Schema.String,
      placeholders: Schema.Array(
        Schema.Struct({ shape: Schema.String, placeholder: Schema.Finite, local: Schema.Boolean }),
      ),
    }),
  ),
})
function layouts(deck: DeckReader) {
  const values = []
  let after: string | undefined
  do {
    const result = read(deck, { what: 'object', place: 'Slide designs', role: 'editor', limit: 1, after })
    if ('refused' in result) throw Error(result.message)
    expect(result.objects).toHaveLength(1)
    const item = result.objects?.[0]
    if (!item) throw Error('Missing layout')
    expect(item.text).not.toMatch(/Click to edit|ppt\//)
    values.push(Schema.decodeUnknownSync(design)(JSON.parse(item.text)))
    after = result.next
  } while (after !== undefined && values.length < 50)
  expect(after).toBeUndefined()
  return values
}
it('D03 binds two slide placeholders by ID with an override, a renamed layout and an inherited master position [cap:SL-06] [cap:CMD-DECK-SET-DESIGN-LAYOUT]', () => {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Two Content', title: 'Split', texts: ['West', 'East'], where: 'end' })
  const values = layouts(file.deck)
  const split = values.find((item) => item.name === 'Two Content')
  const [first, second] = file.shapes(1).slice(1)
  const title = split?.master.placeholders.find((item) => item.type === 'title'),
    [left, right] = split?.placeholders.filter((item) => item.type === 'obj') ?? []
  if (!title || !split || !first || !second || !left || !right) throw Error('Missing comparison slide')
  const base = { edit: 'setDesignLayout', layout: split.id }
  const box = { x: 31, y: 44, width: 488, height: 62 }
  const original = file.does(
    { ...base, action: 'editMaster', placeholders: [{ id: title.id, position: box }] },
    { ...base, action: 'editLayout', name: 'Revised' },
  )
  const renamed = layouts(readDeck(asFile(file.deck)).deck).find((item) => item.id === split.id)
  expect(renamed?.name).toBe('Revised')
  expect(renamed?.placeholders[0]).toMatchObject({ local: false, position: box })
  const local = file.does({ edit: 'setPosition', shapes: [first.id], x: 83 })
  const assign = {
    ...base,
    action: 'bind',
    slide: 'Slide 1',
    placeholders: [
      { id: right.id, shape: first.id },
      { id: left.id, shape: second.id },
    ],
  }
  const swapped = file.does(assign)
  const current = layouts(file.deck).find((item) => item.id === split.id)
  expect(current?.slides[0]?.placeholders).toContainEqual({ shape: first.id, placeholder: right.id, local: true })
  expect(current?.slides[0]?.placeholders).toContainEqual({ shape: second.id, placeholder: left.id, local: false })
  const after = new TryDeck(file.save())
  const reopen = readDeck(asFile(after.deck)).deck
  const tree = reopen.tree(reopen.slides[0]?.path ?? '')
  expect(JSON.stringify(tree)).toContain('West')
  expect(JSON.stringify(tree)).toContain('East')
  expect(at(after.shapes(1)[1]?.element, 'p:spPr', 'a:xfrm', 'a:off')?.attributes['x']).toBe(String(83 * 12700))
  const snapshot = file.save()
  for (const change of [
    { ...assign, placeholders: [assign.placeholders[0], assign.placeholders[0]] },
    { ...base, action: 'editMaster', placeholders: [{ id: title.id, position: null }] },
    { ...base, action: 'createMaster' },
    { ...base, action: 'editLayout', name: 'Blank' },
  ]) {
    expect(file.tries(change)).toHaveProperty('refused', 'invalid')
    expect(file.save()).toEqual(snapshot)
  }
  file.shared.takeBack(swapped)
  file.shared.takeBack(local)
  file.shared.takeBack(original)
  expect(layouts(file.deck)).toEqual(values)
})
