import { refuse } from '@office/core'
import { pdfBates } from '../store/pdf-bates.ts'
import type { Work } from './keeper.ts'
export async function reserveBates(work: Work, artifact: string, labels: readonly string[]) {
  if (labels.length === 0) return undefined
  const count = await work.tx.tell(pdfBates.reserve, { artifact, labels })
  return count === labels.length
    ? undefined
    : refuse('changed_since', 'A Bates label is in use. Choose another prefix or starting number.')
}
export async function replaceBates(work: Work, artifact: string, labels: readonly string[]) {
  await work.tx.tell(pdfBates.release, { artifact })
  return reserveBates(work, artifact, labels)
}
