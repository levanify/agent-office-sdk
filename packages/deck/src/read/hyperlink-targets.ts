import { mayOpen } from '@office/draw'
import { child, type Element } from '@office/ooxml'
import { slideAddress, type CellPlace } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { readReference, kindOfRelation } from '../model/relations.ts'
import { bodyIn } from '../model/shape-body.ts'
import { aboutShape } from '../model/shape-tree.ts'
import type { ShapeView } from '../model/shapes.ts'
import { paragraphsOf, runsOf, runSettings, type Stretch } from '../model/text-body.ts'

interface Destination {
  readonly to: string
  readonly tip?: string
}
export interface Hyperlink extends Destination {
  readonly part?: Stretch
}

function destination(deck: DeckReader, parent: Element | undefined): Destination | undefined {
  const link = child(parent, 'a:hlinkClick')
  const reference = readReference(link?.attributes['r:id'])
  if (reference === undefined) return undefined
  const kind = kindOfRelation(reference.type)
  const tip = link?.attributes['tooltip']
  const hint = tip === undefined ? {} : { tip }
  if (reference.external)
    return kind === 'hyperlink' && mayOpen(reference.target) ? { to: reference.target, ...hint } : undefined
  if (kind !== 'slide') return undefined
  const slide = deck.slides.find((s) => s.path === reference.target)
  return slide === undefined ? undefined : { to: slideAddress(deck, slide), ...hint }
}
export function hyperlinkTargets(
  deck: DeckReader,
  shape: ShapeView,
  cell?: CellPlace,
): { readonly hyperlinks?: readonly Hyperlink[] } {
  const whole = cell === undefined ? destination(deck, aboutShape(shape.element)) : undefined
  const hyperlinks: Hyperlink[] = whole === undefined ? [] : [whole]
  let offset = 0
  for (const paragraph of paragraphsOf(bodyIn(shape, cell))) {
    for (const run of runsOf(paragraph)) {
      const from = offset
      offset += run.text.length
      const link = destination(deck, runSettings(run.element))
      if (link === undefined || from === offset) continue
      const last = hyperlinks.at(-1)
      if (last?.part?.to === from && last.to === link.to && last.tip === link.tip)
        hyperlinks[hyperlinks.length - 1] = { ...link, part: { from: last.part.from, to: offset } }
      else hyperlinks.push({ ...link, part: { from, to: offset } })
    }
    offset++
  }
  return hyperlinks.length === 0 ? {} : { hyperlinks }
}
