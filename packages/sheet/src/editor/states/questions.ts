import { defineStates } from '@office/core'
import type { RawEdit } from '@office/core'
import type { Choice, ChoiceKeys, Spot, SpotKeys } from './choosing.ts'

export interface Sent {
  readonly id: number
  readonly sheet: string
  readonly at: Spot
  readonly cell: SpotKeys
  readonly text: string
  readonly everywhere: ChoiceKeys | undefined
  readonly draft: number
  readonly sure?: true
}
export type Question = { readonly id: number; readonly message: string } & (
  | {
      readonly kind: 'notSaved'
      readonly sheet: string
      readonly cell: SpotKeys
      readonly text: string
      readonly draft: number
      readonly why: 'refused' | 'changed' | 'locked' | 'deleted'
    }
  | { readonly kind: 'doubt'; readonly sent: Sent; readonly says: string }
  | { readonly kind: 'lost'; readonly turn: number; readonly says: string }
  | { readonly kind: 'merge' }
  | { readonly kind: 'report' }
  | { readonly kind: 'refused'; readonly says: string }
  | {
      readonly kind: 'confirm'
      readonly says: string
      readonly yes: string
      readonly edits: readonly RawEdit[]
      readonly begun: { readonly since: number; readonly shape: string; readonly lands?: Choice | undefined }
    }
)
export type QuestionEvent =
  { readonly kind: 'ask'; readonly question: Question } | { readonly kind: 'answered'; readonly id: number }

export const questions = defineStates({
  name: 'questions',
  start: (first: readonly Question[]): readonly Question[] => first,
  step: (list: readonly Question[], event: QuestionEvent): readonly Question[] => {
    if (event.kind === 'ask')
      return list.some(
        (q) =>
          q.id === event.question.id ||
          (q.kind === 'lost' && event.question.kind === 'lost' && q.turn === event.question.turn),
      )
        ? list
        : [...list, event.question]
    return list[0]?.id === event.id ? list.slice(1) : list
  },
})
