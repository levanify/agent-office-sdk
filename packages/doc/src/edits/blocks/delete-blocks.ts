import { defineEdit, isRefusal } from '@office/core'
import { z } from 'zod'
import { checkFields, removing } from '../../model/block-steps.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { At, blocksAt, keepsLinks, lostLinks } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const deleteBlocks = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'deleteBlocks',
  says: 'Deletes paragraphs and tables, with what is in them. A section break on a deleted paragraph stays',
  input: z.strictObject({ blocks: z.array(At).min(1).max(5_000), linksMayGo: z.boolean().optional() }),
  resolve: (doc, input, context) => {
    const blocks = blocksAt(doc, input.blocks)
    if (isRefusal(blocks)) return blocks
    const wrong = checkFields(doc, blocks), making = new Making(doc, context), lost = lostLinks(doc, blocks.map((b) => b.element), [])
    return wrong ?? keepsLinks(lost, input.linksMayGo) ?? making.steps([...removing(doc, blocks, making.block), ...lost])
  },
  example: { blocks: ['paragraph 1'] },
})
