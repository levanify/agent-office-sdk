import { defineEdit, isRefusal, type UserText } from '@office/core'
import { endedLinks, EndInput, endReasons, typedFromOld } from '@office/draw'
import { writeSpot } from '../../model/address.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { seatOf } from '../../model/file-order.ts'
import { markOf, textOffset } from '../../model/ids.ts'
import { freeLink } from '../../model/link-controls.ts'
import { Making } from '../../model/making.ts'
import type { Step } from '../../model/steps.ts'
import { asSteps } from '../undo/put-back.ts'

function reachOf(doc: DocReader, at: string): UserText | undefined {
  const seat = seatOf(doc, at)
  return seat?.paragraph === undefined || seat.words === undefined ? undefined : writeSpot({ block: seat.id, words: { from: textOffset(seat.words.from), to: textOffset(seat.words.to), was: markOf(doc.inline(seat.paragraph).text) } })
}
export const removeLink = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'removeLink', refuses: [...asSteps.refuses, ...endReasons],
  says: 'Cuts the connection to the other file. The number stays, as if typed',
  input: EndInput,
  resolve: (doc, input, context) => {
    const ended = endedLinks(doc, input, context), making = new Making(doc, context)
    if (isRefusal(ended)) return ended
    for (const link of ended.links) freeLink(making, link)
    const notes = ended.unconfirmed.flatMap(({ at }): readonly Step[] => { const reach = reachOf(doc, at), source = reach === undefined ? undefined : typedFromOld(context, reach); return source === undefined ? [] : [{ kind: 'source', id: source.id, source }] })
    return making.steps([...ended.links.map(({ id }) => ({ kind: 'link', id, link: null }) as const), ...notes])
  },
  example: { at: 'paragraph 1' },
})
