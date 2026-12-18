import { defineStates } from '@office/core'
import { choosing, oneCell, sameChoice, type Choice, type ChoiceKeys, type Choosing, type Spot } from './choosing.ts'
import { dragging, type Dragging, type DraggingEvent } from './dragging.ts'
import { questions, type Question, type Sent } from './questions.ts'
import { mayPoint, typing, type Begin, type Typing, type TypingEvent } from './typing.ts'

export type Doing =
  | { readonly kind: 'looking' }
  | { readonly kind: 'typing'; readonly field: Typing; readonly attempt: number; readonly pointing: Spot | undefined }
  | { readonly kind: 'dragging'; readonly drag: Dragging }
export interface SheetEditor {
  readonly sheet: string
  readonly choice: Choice
  readonly doing: Doing
  readonly sending: readonly Sent[]
  readonly questions: readonly Question[]
  readonly made: number
}
type Ask = Question extends infer Q ? (Q extends Question ? Omit<Q, 'id'> : never) : never
export type EditorEvent =
  | { readonly kind: 'choose'; readonly with: Choosing }
  | { readonly kind: 'show'; readonly sheet: string; readonly choice: Choice }
  | { readonly kind: 'begin'; readonly field: Begin }
  | { readonly kind: 'type'; readonly with: TypingEvent }
  | { readonly kind: 'point'; readonly from: Spot; readonly reference: string; readonly more?: boolean }
  | { readonly kind: 'finish'; readonly choice: Choice; readonly everywhere?: ChoiceKeys | undefined }
  | { readonly kind: 'cancel' }
  | { readonly kind: 'drag'; readonly drag: Dragging }
  | { readonly kind: 'dragOn'; readonly with: DraggingEvent }
  | { readonly kind: 'drop' }
  | { readonly kind: 'saved'; readonly id: number }
  | { readonly kind: 'taken'; readonly attempt: number; readonly message: string }
  | { readonly kind: 'ask'; readonly question: Ask }
  | { readonly kind: 'answered'; readonly id: number }
  | { readonly kind: 'typeAgain'; readonly id: number; readonly at: Spot | undefined; readonly text: string; readonly message: string }
  | { readonly kind: 'moved'; readonly sheet: string; readonly choice: Choice; readonly field: Typing | undefined; readonly pointing: Spot | undefined; readonly message: string }

const looking = { kind: 'looking' } as const
export const questionShown = (s: SheetEditor): Question | undefined => (s.doing.kind === 'looking' ? s.questions[0] : undefined)
export const fieldOf = (s: SheetEditor): Typing | undefined => (s.doing.kind === 'typing' ? s.doing.field : undefined)
export const keyboardIn = (s: SheetEditor): 'field' | 'question' | 'grid' => (s.doing.kind === 'typing' ? 'field' : questionShown(s) === undefined ? 'grid' : 'question')

function finish(s: SheetEditor, choice: Choice, everywhere: ChoiceKeys | undefined): SheetEditor {
  if (s.doing.kind !== 'typing') return s
  const { field, attempt } = s.doing, back = { ...s, sheet: field.sheet, choice, doing: looking }
  if (field.text === field.original && everywhere === undefined) return back
  return { ...back, made: s.made + 1, sending: [...s.sending, { id: s.made + 1, sheet: field.sheet, at: field.at, cell: field.cell, text: field.text, everywhere, draft: attempt }] }
}
function lose(s: SheetEditor, why: 'locked' | 'deleted', message: string): SheetEditor {
  if (s.doing.kind !== 'typing') return s
  const { field, attempt } = s.doing, back = { ...s, sheet: field.sheet, doing: looking }
  if (field.text === field.original) return back
  return { ...back, made: s.made + 1, questions: [...s.questions, { id: s.made + 1, kind: 'notSaved', sheet: field.sheet, cell: field.cell, text: field.text, draft: attempt, why, message }] }
}
const began = (s: SheetEditor, field: Begin): SheetEditor => ({ ...s, sheet: field.sheet, made: s.made + 1, doing: { kind: 'typing', field: typing.start(field), attempt: s.made + 1, pointing: undefined } })
function retyped(s: SheetEditor, { id, at, text, message }: Extract<EditorEvent, { readonly kind: 'typeAgain' }>): SheetEditor {
  const asked = questionShown(s)
  if (asked?.kind !== 'notSaved' || asked.id !== id) return s
  if (at === undefined) return { ...s, questions: s.questions.map((q) => (q === asked ? { ...asked, why: 'deleted', text, message } : q)) }
  return began({ ...s, questions: questions.step(s.questions, { kind: 'answered', id }), choice: oneCell(at) }, { sheet: asked.sheet, at, cell: asked.cell, text, original: undefined, way: 'full', place: 'cell' })
}
function moved(s: SheetEditor, event: Extract<EditorEvent, { readonly kind: 'moved' }>): SheetEditor {
  const choice = sameChoice(s.choice, event.choice) ? s.choice : event.choice, here = choice === s.choice && event.sheet === s.sheet ? s : { ...s, sheet: event.sheet, choice }
  if (here.doing.kind === 'dragging') return here === s ? s : { ...here, doing: looking }
  if (here.doing.kind !== 'typing') return here
  if (event.field === undefined) return lose(here, 'deleted', event.message)
  return { ...here, doing: { ...here.doing, field: event.field, pointing: event.pointing } }
}
export const sheetEditor = defineStates({
  name: 'sheetEditor',
  start: (begin: { readonly sheet: string; readonly choice: Choice }): SheetEditor => ({ ...begin, doing: looking, sending: [], questions: [], made: 0 }),
  step: (s: SheetEditor, event: EditorEvent): SheetEditor => {
    const { doing } = s
    switch (event.kind) {
      case 'choose': {
        if (doing.kind === 'typing' || questionShown(s) !== undefined) return s
        const choice = choosing.step(s.choice, event.with)
        return choice === s.choice ? s : { ...s, choice }
      }
      case 'show': return doing.kind === 'dragging' || questionShown(s) !== undefined || s.sheet === event.sheet ? s : { ...s, sheet: event.sheet, choice: doing.kind === 'typing' ? s.choice : event.choice }
      case 'begin': return doing.kind !== 'looking' || questionShown(s) !== undefined ? s : began(s, event.field)
      case 'type': {
        if (doing.kind !== 'typing') return s
        const field = typing.step(doing.field, event.with)
        return field === doing.field ? s : { ...s, doing: { ...doing, field, pointing: field.pointed === undefined ? undefined : doing.pointing } }
      }
      case 'point': return doing.kind !== 'typing' || !mayPoint(doing.field) ? s : { ...s, doing: { ...doing, field: typing.step(doing.field, { kind: 'point', reference: event.reference, more: event.more === true }), pointing: event.from } }
      case 'finish': return finish(s, event.choice, event.everywhere)
      case 'cancel': return doing.kind === 'typing' ? { ...s, sheet: doing.field.sheet, doing: looking } : doing.kind === 'dragging' ? { ...s, doing: looking } : s
      case 'drag': return doing.kind !== 'looking' || questionShown(s) !== undefined ? s : { ...s, doing: { kind: 'dragging', drag: dragging.start(event.drag) } }
      case 'dragOn': {
        if (doing.kind !== 'dragging') return s
        const drag = dragging.step(doing.drag, event.with)
        return drag === doing.drag ? s : { ...s, doing: { kind: 'dragging', drag } }
      }
      case 'drop': return doing.kind === 'dragging' ? { ...s, doing: looking } : s
      case 'saved': return s.sending.some((t) => t.id === event.id) ? { ...s, sending: s.sending.filter((t) => t.id !== event.id) } : s
      case 'taken': return doing.kind === 'typing' && doing.attempt === event.attempt ? lose(s, 'locked', event.message) : s
      case 'ask': {
        const list = questions.step(s.questions, { kind: 'ask', question: { ...event.question, id: s.made + 1 } })
        return list === s.questions ? s : { ...s, made: s.made + 1, questions: list }
      }
      case 'answered': return questionShown(s)?.id === event.id ? { ...s, questions: questions.step(s.questions, { kind: 'answered', id: event.id }) } : s
      case 'typeAgain': return retyped(s, event)
      case 'moved': return moved(s, event)
    }
  },
})
