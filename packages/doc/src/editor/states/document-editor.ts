import { defineStates } from '@office/core'
import { dragging, type Dragging, type DraggingEvent } from './dragging.ts'
import { questions, type Question } from './questions.ts'

export interface DocumentEditing { readonly picture: string | undefined; readonly drag: Dragging | undefined; readonly questions: readonly Question[]; readonly made: number }
type Ask = Question extends infer Q ? (Q extends Question ? Omit<Q, 'id'> : never) : never
export type EditingEvent =
  | { readonly kind: 'choosePicture'; readonly picture: string | undefined }
  | { readonly kind: 'drag'; readonly drag: Dragging }
  | { readonly kind: 'dragOn'; readonly with: DraggingEvent }
  | { readonly kind: 'drop' }
  | { readonly kind: 'ask'; readonly question: Ask }
  | { readonly kind: 'answered'; readonly id: number }

export const questionShown = (s: DocumentEditing): Question | undefined => (s.drag === undefined ? s.questions[0] : undefined)
export const documentEditor = defineStates({
  name: 'documentEditor',
  start: (picture: string | undefined): DocumentEditing => ({ picture, drag: undefined, questions: [], made: 0 }),
  step: (s: DocumentEditing, event: EditingEvent): DocumentEditing => {
    switch (event.kind) {
      case 'choosePicture': return s.drag !== undefined || s.picture === event.picture ? s : { ...s, picture: event.picture }
      case 'drag': return s.drag !== undefined || questionShown(s) !== undefined ? s : { ...s, drag: dragging.start(event.drag) }
      case 'dragOn': return s.drag === undefined ? s : { ...s, drag: dragging.step(s.drag, event.with) }
      case 'drop': return s.drag === undefined ? s : { ...s, drag: undefined }
      case 'ask': {
        const list = questions.step(s.questions, { kind: 'ask', question: { ...event.question, id: s.made + 1 } })
        return list === s.questions ? s : { ...s, made: s.made + 1, questions: list }
      }
      case 'answered': return questionShown(s)?.id === event.id ? { ...s, questions: questions.step(s.questions, { kind: 'answered', id: event.id }) } : s
    }
  },
})
