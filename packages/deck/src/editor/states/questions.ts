import { defineStates, type Draft, type RawEdit } from '@office/core'

export interface Typed { readonly at: string; readonly text: string; readonly draft: Draft }
export type Question = { readonly id: number; readonly message: string } & (
  | { readonly kind: 'notSaved'; readonly at: string; readonly text: string; readonly why: 'refused' | 'locked' | 'deleted'; readonly draft?: Draft | undefined }
  | { readonly kind: 'lost'; readonly turn: number; readonly says: string; readonly at: readonly string[] }
  | { readonly kind: 'refused'; readonly says: string; readonly at: readonly string[] }
  | { readonly kind: 'confirm'; readonly says: string; readonly title: string; readonly yes: string; readonly no: string; readonly edits: readonly RawEdit[]; readonly typed?: Typed | undefined })
export type QuestionEvent = { readonly kind: 'ask'; readonly question: Question } | { readonly kind: 'answered'; readonly id: number }

export const questions = defineStates({
  name: 'questions',
  start: (first: readonly Question[]): readonly Question[] => first,
  step: (list: readonly Question[], event: QuestionEvent): readonly Question[] => {
    if (event.kind === 'ask') return list.some((q) => q.id === event.question.id || q.kind === 'lost' && event.question.kind === 'lost' && q.turn === event.question.turn) ? list : [...list, event.question]
    return list[0]?.id === event.id ? list.slice(1) : list
  },
})
