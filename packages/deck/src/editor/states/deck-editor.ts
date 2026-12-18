import { defineStates, type Draft } from '@office/core'
import { choosing, sameChoice, type Choice, type Choosing } from './choosing.ts'
import { dragging, type Dragging, type DraggingEvent, type Held, type Point } from './dragging.ts'
import { questions, type Question } from './questions.ts'

export type Doing =
  | { readonly kind: 'looking' }
  | { readonly kind: 'dragging'; readonly drag: Dragging }
  | { readonly kind: 'placing'; readonly what: string }
  | { readonly kind: 'cropping'; readonly shape: string; readonly drag: Dragging | undefined }
  | { readonly kind: 'writing'; readonly at: string; readonly attempt: number }
export interface DeckEditor {
  readonly choice: Choice
  readonly doing: Doing
  readonly questions: readonly Question[]
  readonly made: number
}
type Ask = Question extends infer Q ? (Q extends Question ? Omit<Q, 'id'> : never) : never
export type EditorEvent =
  | { readonly kind: 'choose'; readonly with: Choosing }
  | { readonly kind: 'drag'; readonly held: Held; readonly from: Point }
  | { readonly kind: 'dragOn'; readonly with: DraggingEvent }
  | { readonly kind: 'drop' }
  | { readonly kind: 'place'; readonly what: string }
  | { readonly kind: 'crop'; readonly shape: string }
  | { readonly kind: 'write'; readonly at: string; readonly shape: string; readonly cells: Choice['cells'] }
  | { readonly kind: 'stop' }
  | { readonly kind: 'taken'; readonly attempt: number; readonly message: string; readonly text: string; readonly draft?: Draft | undefined }
  | { readonly kind: 'ask'; readonly question: Ask }
  | { readonly kind: 'answered'; readonly id: number }
  | { readonly kind: 'moved'; readonly choice: Choice; readonly writing: 'stays' | 'gone'; readonly message: string; readonly text: string; readonly draft?: Draft | undefined }

const looking = { kind: 'looking' } as const
export const questionShown = (s: DeckEditor): Question | undefined => (s.doing.kind === 'looking' ? s.questions[0] : undefined)
export const dragOf = (s: DeckEditor): Dragging | undefined => (s.doing.kind === 'dragging' ? s.doing.drag : s.doing.kind === 'cropping' ? s.doing.drag : undefined)
export const writingAt = (s: DeckEditor): string | undefined => (s.doing.kind === 'writing' ? s.doing.at : undefined)

function lose(s: DeckEditor, why: 'locked' | 'deleted', { message, text, draft }: Pick<Extract<EditorEvent, { readonly kind: 'taken' }>, 'message' | 'text' | 'draft'>): DeckEditor {
  if (s.doing.kind !== 'writing') return s
  const back = { ...s, doing: looking }
  return text === '' ? back : { ...back, made: s.made + 1, questions: [...s.questions, { id: s.made + 1, kind: 'notSaved', at: s.doing.at, text, why, message, draft }] }
}
function moved(s: DeckEditor, event: Extract<EditorEvent, { readonly kind: 'moved' }>): DeckEditor {
  const { choice, writing } = event, here = sameChoice(s.choice, choice) ? s : { ...s, choice }, { doing } = here
  if (doing.kind === 'writing') return writing === 'gone' ? lose(here, 'deleted', event) : here
  const lost = doing.kind === 'dragging' ? choice.slide !== s.choice.slide || s.choice.shapes.some((id) => !choice.shapes.includes(id)) : doing.kind === 'cropping' && !choice.shapes.includes(doing.shape)
  return lost ? { ...here, doing: looking } : here
}
export const deckEditor = defineStates({
  name: 'deckEditor',
  start: (slide: string): DeckEditor => ({ choice: choosing.start(slide), doing: looking, questions: [], made: 0 }),
  step: (s: DeckEditor, event: EditorEvent): DeckEditor => {
    const { doing } = s, asking = questionShown(s) !== undefined
    switch (event.kind) {
      case 'choose': {
        if (asking || doing.kind === 'dragging') return s
        const choice = choosing.step(s.choice, event.with)
        if (choice === s.choice) return doing.kind === 'cropping' || doing.kind === 'writing' ? { ...s, doing: looking } : s
        return { ...s, choice, doing: doing.kind === 'placing' && choice.slide !== s.choice.slide ? doing : looking }
      }
      case 'drag': {
        if (asking || doing.kind === 'dragging') return s
        const drag = dragging.start(event)
        return doing.kind === 'cropping' && event.held.kind === 'crop' ? { ...s, doing: { ...doing, drag } } : { ...s, doing: { kind: 'dragging', drag } }
      }
      case 'dragOn': {
        const before = dragOf(s), drag = before === undefined ? undefined : dragging.step(before, event.with)
        if (drag === undefined || drag === before) return s
        return doing.kind === 'cropping' ? { ...s, doing: { ...doing, drag } } : { ...s, doing: { kind: 'dragging', drag } }
      }
      case 'drop': return doing.kind === 'dragging' ? { ...s, doing: looking } : doing.kind === 'cropping' && doing.drag !== undefined ? { ...s, doing: { ...doing, drag: undefined } } : s
      case 'place': return asking || doing.kind === 'dragging' ? s : { ...s, doing: { kind: 'placing', what: event.what } }
      case 'crop': return asking || doing.kind === 'dragging' ? s : { ...s, choice: choosing.step(s.choice, { kind: 'shapes', shapes: [event.shape] }), doing: { kind: 'cropping', shape: event.shape, drag: undefined } }
      case 'write': {
        if (asking || doing.kind === 'dragging' || doing.kind === 'writing' && doing.at === event.at) return s
        const choice = event.cells === undefined ? choosing.step(s.choice, { kind: 'shapes', shapes: [event.shape] }) : choosing.step(s.choice, { kind: 'cells', table: event.shape, cells: event.cells })
        return { ...s, choice, made: s.made + 1, doing: { kind: 'writing', at: event.at, attempt: s.made + 1 } }
      }
      case 'stop': return doing.kind === 'looking' ? s : { ...s, doing: looking }
      case 'taken': return doing.kind === 'writing' && doing.attempt === event.attempt ? lose(s, 'locked', event) : s
      case 'ask': {
        const list = questions.step(s.questions, { kind: 'ask', question: { ...event.question, id: s.made + 1 } })
        return list === s.questions ? s : { ...s, made: s.made + 1, questions: list }
      }
      case 'answered': return questionShown(s)?.id === event.id ? { ...s, questions: questions.step(s.questions, { kind: 'answered', id: event.id }) } : s
      case 'moved': return moved(s, event)
    }
  },
})
