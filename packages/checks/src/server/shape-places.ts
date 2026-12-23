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
