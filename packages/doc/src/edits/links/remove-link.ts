import { defineEdit, isRefusal } from '@office/core'
import { endedLinks, EndInput, endReasons, typedFromOld } from '@office/draw'
import { readSpot, writeSpot } from '../../model/address.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { freeLink } from '../../model/link-controls.ts'
import { Making } from '../../model/making.ts'
import type { Step } from '../../model/steps.ts'
import { asSteps } from '../undo/put-back.ts'

export const removeLink = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'removeLink', refuses: [...asSteps.refuses, ...endReasons],
  says: 'Cuts the connection to the other file. The number stays, as if typed',
  input: EndInput,
  resolve: (doc, input, context) => {
    const ended = endedLinks(doc, input, context), making = new Making(doc, context)
    if (isRefusal(ended)) return ended
    for (const link of ended.links) freeLink(making, link)
    const notes = ended.unconfirmed.flatMap(({ at }): readonly Step[] => { const spot = readSpot(at), source = spot === undefined ? undefined : typedFromOld(context, writeSpot({ block: spot.block })); return source === undefined ? [] : [{ kind: 'source', id: source.id, source }] })
    return making.steps([...ended.links.map(({ id }) => ({ kind: 'link', id, link: null }) as const), ...notes])
  },
  example: { at: 'paragraph 1' },
})
