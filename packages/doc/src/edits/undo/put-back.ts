import { defineInverse, undoWith, type Inverse } from '@office/core'
import { applySteps, checkSteps } from '../../model/apply-steps.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { touchesOf } from '../../model/step-touches.ts'
import { Steps } from '../../model/steps.ts'

export const putBack: Inverse<DocReader, Doc, 'putBack', Steps> = defineInverse<DocReader, Doc>()({
  name: 'putBack', version: 1, stored: Steps, refuses: ['deleted', 'changed_since'], check: checkSteps, touches: touchesOf,
  apply: (doc, edit) => undoWith(putBack, applySteps(doc, edit)),
})
export const asSteps = {
  version: 1, role: 'editor', stored: Steps, check: checkSteps, touches: touchesOf, refuses: ['deleted', 'changed_since'],
  apply: (doc: Doc, edit: Steps) => undoWith(putBack, applySteps(doc, edit)),
} as const
