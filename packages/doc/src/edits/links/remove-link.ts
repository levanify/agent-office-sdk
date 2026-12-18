import { defineEdit, refuse } from '@office/core'
import { linksAt } from '@office/draw'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { freeLink } from '../../model/link-controls.ts'
import { Making } from '../../model/making.ts'
import { At } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const removeLink = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'removeLink',
  says: 'Cuts the connection to the other file. The number stays, as if typed',
  input: z.strictObject({ at: At.describe('The place of the linked number, or the ID of the link. A chart keeps the numbers that it shows') }),
  resolve: (doc, { at }, context) => {
    const links = linksAt(doc, at), making = new Making(doc, context)
    if (links.length === 0) return refuse('invalid', `There is no linked number at ${at}`)
    for (const link of links) freeLink(making, link)
    return making.steps(links.map(({ id }) => ({ kind: 'link', id, link: null })))
  },
  example: { at: 'paragraph 1' },
})
