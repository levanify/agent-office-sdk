import { ChangeId, record } from '@office/core'
import { z } from 'zod'

export const HistoryStep = record({ revision: z.int().nonnegative(), direction: z.enum(['undo', 'redo']), change: ChangeId })
export type HistoryStep = z.input<typeof HistoryStep>
export interface PdfChange {
  readonly change: ChangeId
  readonly edit: string
}
export interface PdfHistory {
  readonly revision: number
  readonly undo: PdfChange | null
  readonly redo: PdfChange | null
}
