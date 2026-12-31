import { Schema } from 'effect'
import { UserText } from '@office/core'
import { placeAt } from '../model/address.ts'
import { bodyIn } from '../model/shape-body.ts'
import { marksIn } from '../model/link-fields.ts'
import type { PairedSlide } from './paired-slides.ts'
import { pointingIn } from './taking-over.ts'
import type { Upload } from './taken-shape.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

const inside = (at: string, place: string): boolean => at === place || at.startsWith(`${place}/`)
export function checkedPlaces(
  { taking, marks }: Upload,
  pairs: readonly PairedSlide[],
  slideIds: readonly string[],
): void {
  const pointing = pointingIn(taking.mine.margin),
    { margin } = taking.work,
    now = new Map(pointingIn(margin).map((p) => [p.id, p.at]))
  for (const p of pointing) {
    const at = now.get(p.id)
    if (marks.typed.has(p.at)) {
      taking.ask(
        p.at,
        'The linked number was typed over in Office. The typed text was kept, and the link was taken away',
      )
      continue
    }
    if (at === undefined) continue
    const place = placeAt(taking.work, at),
      isLost =
        place === undefined ||
        (place.mark !== undefined &&
          place.shape !== undefined &&
          !marksIn(bodyIn(place.shape, place.cell)).includes(place.mark)) ||
        (at.split('/').some((x) => x.startsWith('w_')) && taking.work.addressOf(readUserText(at)) === undefined)
    if (isLost && placeAt(taking.mine, p.at) !== undefined)
      taking.ask(p.at, `The place that ${p.what} belongs to is not in the file that came back`)
  }
  for (const [i, pair] of pairs.entries()) {
    const slide = slideIds[i] ?? ''
    if (pair.unsure)
      for (const p of pointing)
        if (inside(p.at, slide)) taking.ask(p.at, `This slide was found again by a guess, and ${p.what} points to it`)
    for (const shape of pair.shapes)
      if (shape.unsure)
        for (const p of pointing)
          if (inside(p.at, `${slide}/${shape.id}`))
            taking.ask(p.at, `This shape was found again by a guess, and ${p.what} points to it`)
  }
}
