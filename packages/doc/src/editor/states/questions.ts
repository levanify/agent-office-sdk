import { defineStates, type RawEdit } from '@office/core'

export type Question = { readonly id: number; readonly message: string } & (
  | { readonly kind: 'notSaved'; readonly text: string; readonly why: 'refused' | 'never' | 'locked' | 'deleted' }
  | { readonly kind: 'lost'; readonly turn: number; readonly says: string; readonly text: string }
  | { readonly kind: 'refused'; readonly says: string }
  | {
      readonly kind: 'confirm'
      readonly says: string
      readonly title: string
      readonly yes: string
      readonly no: string
      readonly edits: readonly RawEdit[]
    }
)
export type Ask = Question extends infer Q ? (Q extends Question ? Omit<Q, 'id'> : never) : never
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
