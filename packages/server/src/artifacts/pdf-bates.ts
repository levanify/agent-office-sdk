import { Effect } from 'effect'
import { refuse } from '@office/core'
import { pdfBates } from '../store/pdf-bates.ts'
import type { Work } from './keeper.ts'
export const reserveBates = Effect.fn('reserveBates')(function* (
  work: Work,
  artifact: string,
  labels: readonly string[],
) {
  if (labels.length === 0) return undefined
  const count = yield* work.tx.tell(pdfBates.reserve, { artifact, labels })
  return count === labels.length
    ? undefined
    : refuse('changed_since', 'A Bates label is in use. Choose another prefix or starting number.')
})
export const replaceBates = Effect.fn('replaceBates')(function* (
  work: Work,
  artifact: string,
  labels: readonly string[],
) {
  yield* work.tx.tell(pdfBates.release, { artifact })
  return yield* reserveBates(work, artifact, labels)
})
