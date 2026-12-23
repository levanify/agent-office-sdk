import { defineEdit, isRefusal, refuse } from '@office/core'
import { ReviewedUpdateInput, updatedLinks } from '@office/draw'
import { chartsRead } from '../../model/charts.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { showLink } from '../../model/link-controls.ts'
import { Making } from '../../model/making.ts'
import { asSteps } from '../undo/put-back.ts'

export const updateLinks = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'updateLinks',
  says: 'Takes the present numbers from the files that the text and the charts of this document are linked to',
  input: ReviewedUpdateInput,
  resolve: (doc, input, context) => {
    const next = updatedLinks(doc, input, context, chartsRead(doc)),
      making = new Making(doc, context)
    if (isRefusal(next)) return refuse('invalid', next.message, undefined, next.old)
    const shown = next.links.filter((link) => showLink(making, link))
    const charts = next.charts ?? [],
      count = shown.length + charts.length
    return count === 0
      ? refuse('invalid', 'Those linked numbers are not in the text any more')
      : making.steps(
          [
            ...shown.map((link) => ({ kind: 'link', id: link.id, link }) as const),
            ...charts.map((step) => ({ kind: 'chart', step }) as const),
          ],
          count,
        )
  },
  example: { links: 'all' },
})
