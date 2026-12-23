import { readDeck, shapesOn } from '@office/deck'
import { readPlacement } from '@office/draw'
import { at } from '@office/ooxml'
import { given } from './changed-in-office.ts'
import type { Caller } from './test-office.ts'

export async function placesOf(who: Caller, id: string): Promise<Readonly<Record<string, number>>> {
  const { deck } = readDeck(await given(who, id)),
    slide = deck.slides[0]
  return Object.fromEntries(
    (slide === undefined ? [] : shapesOn(deck.tree(slide.path))).map((s) => [
      s.name,
      readPlacement(at(s.element, 'p:spPr', 'a:xfrm')).x,
    ]),
  )
}
export async function groupOn(who: Caller, id: string): Promise<string> {
  const { deck } = readDeck(await given(who, id)),
    [slide] = deck.slides,
    group = slide === undefined ? undefined : shapesOn(deck.tree(slide.path)).find((s) => s.kind === 'group')
  if (group === undefined) throw new Error('No shapes are grouped on the first slide')
  return `Slide 1/${group.name}`
}
