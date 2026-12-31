import { Result } from 'effect'
import { readAs, isRefusal, placeFrom, refuse, type Place, type Refusal } from '@office/core'
import { anchorOf, findPlace, shapeAddress, slideAddress, type Found } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { SlideId } from '../model/ids.ts'
import { shapesOn } from '../model/shapes.ts'

export function placeOf(deck: DeckReader, address: string): Place | undefined {
  const anchor = deck.anchorFor(address)
  return anchor === undefined || deck.addressOf(anchor) === undefined ? undefined : placeFrom(anchor)
}
const settled = (place: string): string => {
  const [slide = '', shape, third = '', ...rest] = place.split('/')
  if (shape?.startsWith('s_') !== true) return shape === 'notes' ? `${slide}/notes` : slide
  const inside = third === 'table' || third === 'text' ? rest : [third, ...rest],
    [first = '', second = ''] = inside
  return [
    slide,
    shape,
    ...(first.startsWith('w_') && second.startsWith('g_') ? inside.slice(0, 3) : first.startsWith('t_') ? [first] : []),
  ].join('/')
}
export function shownPlace(deck: DeckReader, place: string): Place | undefined {
  const anchor = /^[lom]_/.test(place)
    ? homeOf(deck, place)
    : /^(comments|sources)\//.test(place)
      ? homeOf(deck, place.split('/')[1] ?? '')
      : place.startsWith('p_')
        ? settled(place)
        : undefined
  return anchor === undefined || Result.isFailure(readAs(SlideId, anchor.split('/')[0])) ? undefined : placeFrom(anchor)
}
const homeOf = ({ margin }: DeckReader, id: string): string | undefined =>
  [...margin.links, ...margin.sources, ...margin.comments].find((x) => x.id === id)?.at
const ownParts = { '/firstSlideNum': 'the slide numbers', '/p:sldSz': 'the slide size', '.glb': 'a 3D model' } as const
export function shownAt(deck: DeckReader, place: Place): string | undefined {
  const at = shownPlace(deck, place),
    [first] = place.split('/')
  if (at !== undefined) {
    const said = findPlace(deck, at)
    return said === undefined ? undefined : deck.addressOf(anchorOf(said))
  }
  if (first === 'title') return 'the title'
  if (first === 'sections') return 'the sections'
  if (first !== 'part') return undefined
  const named = Object.entries(ownParts).find(([end]) => place.endsWith(end))?.[1]
  return named ?? (deck.part(place.slice(5)) === undefined ? undefined : 'the design of the deck')
}
export const partOf = (place: string | undefined): string | undefined =>
  place !== undefined && /^\s*deck\s*$/i.test(place) ? undefined : place
export function nearTo(
  deck: DeckReader,
  place: string | undefined,
): ((anchor: string) => boolean) | Refusal<'invalid'> {
  const at = partOf(place) === undefined || place === undefined ? undefined : found(deck, place)
  if (isRefusal(at)) return at
  const here = at === undefined ? undefined : anchorOf(at)
  return (anchor) =>
    here === undefined || anchor === here || anchor.startsWith(`${here}/`) || here.startsWith(`${anchor}/`)
}
export function found(deck: DeckReader, address: string): Found | Refusal<'invalid'> {
  const there = findPlace(deck, address)
  if (there !== undefined && deck.addressOf(anchorOf(there)) !== undefined) return there
  const slide = findPlace(deck, address.split('/')[0] ?? '')?.slide
  if (slide === undefined)
    return refuse(
      'invalid',
      `There is nothing at "${address}". This deck has ${deck.slides.length} slides. Name one, such as "Slide 1", or a shape on it, such as "Slide 1/Title 1"`,
    )
  return refuse(
    'invalid',
    `There is nothing at "${address}". ${slideAddress(deck, slide)} has: ${shapesOn(deck.tree(slide.path))
      .slice(0, 30)
      .map((s) => shapeAddress(deck, slide, s))
      .join(', ')}`,
  )
}
