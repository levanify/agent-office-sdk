import { defineEdit, isRefusal, refuse } from '@office/core'
import { UpdateInput, updatedLinks } from '@office/draw'
import type { Doc, DocReader } from '../../model/doc.ts'
import { showLink } from '../../model/link-controls.ts'
import { Making } from '../../model/making.ts'
import { asSteps } from '../undo/put-back.ts'

export const updateLinks = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'updateLinks',
  says: 'Takes the present numbers from the files that this document is linked to',
  input: UpdateInput,
  resolve: (doc, input, context) => {
    const next = updatedLinks(doc, input, context), making = new Making(doc, context)
    if (isRefusal(next)) return refuse('invalid', next.message)
    const shown = next.links.filter((link) => showLink(making, link))
    return shown.length === 0 ? refuse('invalid', 'Those linked numbers are not in the text any more') : making.steps(shown.map((link) => ({ kind: 'link', id: link.id, link })), shown.length)
  },
  example: { links: 'all' },
})
