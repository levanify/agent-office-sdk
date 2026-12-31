import { Schema } from 'effect'
import { isRefusal } from '@office/core'
import { read, readDeck, type DeckReader } from '@office/deck'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, TryDeck } from './try-deck.ts'

function background(deck: DeckReader, slide: string) {
  const result = read(deck, {
    what: 'object',
    place: 'Background of ' + slide,
    role: 'viewer',
    limit: 1,
    after: undefined,
  })
  expect(result).not.toHaveProperty('refused')
  if (isRefusal(result)) throw new Error(result.message)
  const item = result.objects?.[0]
  expect(item?.kind).toBe('background')
  if (item === undefined) throw new Error('Missing slide background')
  const value = Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Json))(JSON.parse(item.text))
  return value
}

it('D03 inspects master, layout and local fills without exposing the source of a picture [cap:SL-03] [cap:CMD-DECK-SET-BACKGROUND]', () => {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Title Slide', title: 'Forecast', where: 'end' },
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
  )
  const layout = background(file.deck, 'Slide 1'),
    master = background(file.deck, 'Slide 2')
  expect(layout).toMatchObject({ source: 'layout', fill: { kind: 'solid' } })
  expect(master).toMatchObject({ source: 'master', fill: { kind: 'solid' } })
  expect(layout).not.toEqual(master)
  const first = file.deck.slides[0]?.id
  if (first === undefined) throw new Error('Missing first slide')
  const saved = () => {
    const bytes = asFile(file.deck)
    expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
    return readDeck(bytes).deck
  }
  const set = (value: unknown) => file.does({ edit: 'setBackground', slides: [first], background: value })
  set({ fixed: '#135724', opacity: 0.7 })
  expect(background(saved(), first)).toEqual({
    source: 'slide',
    fill: { kind: 'solid', ink: { colour: '#135724', opacity: 0.7 } },
  })
  set({ from: '#123456', to: '#785634', angle: 135 })
  const gradient = background(saved(), first)
  expect(gradient).toMatchObject({
    source: 'slide',
    fill: {
      kind: 'gradient',
      angle: 135,
      stops: [
        { colour: '#123456', at: 0 },
        { colour: '#785634', at: 1 },
      ],
    },
  })
  const image = set({ upload: 'u_logo' })
  const picture = background(saved(), first)
  expect(picture).toMatchObject({ source: 'slide', fill: { kind: 'picture', opacity: 1 } })
  expect(JSON.stringify(picture)).not.toMatch(/u_logo|ppt\/|media|\.png/)
  file.shared.takeBack(image)
  expect(background(saved(), first)).toEqual(gradient)
  file.does({ edit: 'moveSlides', slides: [first], where: 'end' })
  expect(background(saved(), first)).toEqual(gradient)
  set(null)
  expect(background(saved(), 'Slide 2')).toEqual(layout)
  expect(background(saved(), 'Slide 1')).toEqual(master)
})
