import { Schema } from 'effect'
import { UserText, type Context } from '@office/core'
import {
  child,
  element,
  elementsOf,
  numberAt,
  withAttributes,
  withChild,
  withChildren,
  type Element,
} from '@office/ooxml'
import { addingPart, type DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { namespaces } from './names.ts'
import { freeRelation } from './notes.ts'
import { order } from './order.data.ts'
import { keptXml, treePart } from './parts.ts'
import { relationTypes } from './relations.ts'
import { skippedSlide } from './slide-visibility.ts'
import type { SlideEntry } from './slides.ts'
import { newName } from './targets.ts'

export interface SlideRange {
  readonly from: number
  readonly to: number
}
export interface ShowSettings {
  readonly loop: boolean
  readonly slides: SlideRange | undefined
}
const partType = 'application/vnd.openxmlformats-officedocument.presentationml.presProps+xml'
const selections: readonly string[] = ['p:sldAll', 'p:sldRg', 'p:custShow']
const settingsPath = (deck: DeckReader): string | undefined => deck.related(deck.main, 'presProps')

export function showOf(deck: DeckReader): ShowSettings {
  const path = settingsPath(deck),
    show = child(path === undefined ? undefined : deck.tree(path), 'p:showPr'),
    range = child(show, 'p:sldRg'),
    from = numberAt(range, 'st'),
    to = numberAt(range, 'end')
  return {
    loop: ['1', 'true'].includes(show?.attributes['loop'] ?? ''),
    slides: from === undefined || to === undefined || from < 1 || to < from ? undefined : { from, to },
  }
}
export const visibleWithin = (deck: DeckReader, { from, to }: SlideRange): readonly SlideEntry[] =>
  deck.slides.slice(from - 1, to).filter((slide) => !skippedSlide(deck.tree(slide.path)))
function rangeInUse(deck: DeckReader): SlideRange | undefined {
  const { slides } = showOf(deck)
  return slides === undefined || visibleWithin(deck, slides).length === 0 ? undefined : slides
}
export const slidesOfShow = (deck: DeckReader): readonly SlideEntry[] =>
  visibleWithin(deck, rangeInUse(deck) ?? { from: 1, to: deck.slides.length })
export function startOfShow(deck: DeckReader, chosen: string): string {
  const range = rangeInUse(deck),
    number = deck.slides.findIndex((slide) => slide.id === chosen) + 1
  return range === undefined || (number >= range.from && number <= range.to)
    ? chosen
    : (slidesOfShow(deck)[0]?.id ?? chosen)
}
export function showInWords(deck: DeckReader): string {
  const { loop, slides } = showOf(deck),
    range = slides === undefined ? '' : ` slides ${slides.from} to ${slides.to}`
  return loop ? `The show repeats${range}` : range === '' ? '' : `The show has${range}`
}
function withSettings(show: Element, loop: boolean | undefined, slides: SlideRange | null | undefined): Element {
  const next = loop === undefined ? show : withAttributes(show, { loop: loop ? '1' : undefined })
  if (slides === undefined) return next
  const chosen = slides === null ? element('p:sldAll') : element('p:sldRg', { st: slides.from, end: slides.to })
  return withChild(
    withChildren(
      next,
      elementsOf(next).filter((e) => !selections.includes(e.name)),
    ),
    chosen,
    order.show,
  )
}
export function slidesOnHandout(deck: DeckReader): number | undefined {
  const path = settingsPath(deck),
    print = child(path === undefined ? undefined : deck.tree(path), 'p:prnPr'),
    count = Number(/^handouts(\d)$/.exec(print?.attributes['prnWhat'] ?? '')?.[1])
  return Number.isFinite(count) ? count : undefined
}
export const handoutChanges = (deck: DeckReader, slots: number, context: Pick<Context, 'ids'>): readonly DeckChange[] =>
  settingsChanges(deck, context, (tree) =>
    withAttributes(child(tree, 'p:prnPr') ?? element('p:prnPr'), { prnWhat: 'handouts' + slots }),
  )
export const showChanges = (
  deck: DeckReader,
  loop: boolean | undefined,
  slides: SlideRange | null | undefined,
  context: Pick<Context, 'ids'>,
): readonly DeckChange[] =>
  settingsChanges(deck, context, (tree) => withSettings(child(tree, 'p:showPr') ?? element('p:showPr'), loop, slides))
function settingsChanges(
  deck: DeckReader,
  context: Pick<Context, 'ids'>,
  piece: (settings: Element) => Element,
): readonly DeckChange[] {
  const known = settingsPath(deck),
    before = known === undefined ? undefined : deck.tree(known),
    tree =
      before ??
      element('p:presentationPr', { 'xmlns:a': namespaces.a, 'xmlns:r': namespaces.r, 'xmlns:p': namespaces.p })
  const after = withChild(tree, piece(tree), order.presentationSettings)
  if (known !== undefined && before !== undefined)
    return [{ kind: 'partXml', path: Schema.decodeUnknownSync(UserText)(known), xml: keptXml(after) }]
  const path = `ppt/presProps-${newName(context)}.xml`
  return [
    addingPart(path, treePart(partType, after)),
    {
      kind: 'relate',
      path: Schema.decodeUnknownSync(UserText)(deck.main),
      relation: Schema.decodeUnknownSync(UserText)(freeRelation(deck, deck.main)),
      type: Schema.decodeUnknownSync(UserText)(relationTypes.presentationSettings),
      target: Schema.decodeUnknownSync(UserText)(path),
    },
  ]
}
