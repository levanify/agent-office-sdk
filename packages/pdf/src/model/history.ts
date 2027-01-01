import { ChangeId, record } from '@office/core'
import { Schema } from 'effect'

export const HistoryStep = record({
  revision: Schema.Natural,
  direction: Schema.Literals(['undo', 'redo']),
  change: ChangeId,
})
export type HistoryStep = typeof HistoryStep.Encoded
export interface PdfChange {
  readonly change: ChangeId
  readonly edit: string
}
export interface PdfHistory {
  readonly revision: number
  readonly undo: PdfChange | null
  readonly redo: PdfChange | null
}
