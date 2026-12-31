// Everything the editor can be doing, and what each event does to it. No React, no page, no clock: the same event always gives the same state.
export type CellId = string
/** A finished text on its way to the server. Its number never changes, so an answer always finds the right text. */
export interface Waiting { readonly id: number; readonly at: CellId; readonly text: string }
/** A text that could not be saved. It is kept until the person says what to do with it. */
export interface Question extends Waiting { readonly why: 'locked' | 'deleted' | 'refused' }
/** `asked`: we want this cell, and the server has not said yes. That nobody else is known to have it does not make it ours. */
type Doing = { readonly kind: 'looking'; readonly at: CellId } | { readonly kind: 'typing'; readonly at: CellId; readonly text: string; readonly hold: 'asked' | 'mine' }
export interface Editor { readonly doing: Doing; readonly sending: readonly Waiting[]; readonly questions: readonly Question[]; readonly online: boolean; readonly others: readonly CellId[]; readonly gone: readonly CellId[]; readonly made: number }
export type Event =
  | { readonly kind: 'pick' | 'theyHold' | 'theyLetGo' | 'theyDelete' | 'held'; readonly at: CellId } | { readonly kind: 'key'; readonly letter: string } | { readonly kind: 'erase' | 'enter' | 'escape' | 'offline' | 'online' }
  | { readonly kind: 'leave' | 'accepted' | 'refused'; readonly id: number } | { readonly kind: 'putIn'; readonly id: number; readonly at: CellId }

export const start = (at: CellId): Editor => ({ doing: { kind: 'looking', at }, sending: [], questions: [], online: true, others: [], gone: [], made: 0 })
/** The question that is on the screen. A question waits while the person is typing. */
export const question = (s: Editor): Question | undefined => s.doing.kind === 'looking' ? s.questions[0] : undefined
export const free = (s: Editor, at: CellId) => !s.others.includes(at) && !s.gone.includes(at)
/** Can the text of the question go back to where it was typed? */
export const mayReturn = (s: Editor) => { const asked = question(s); return asked !== undefined && free(s, asked.at) }
/** Where the keyboard goes. One place, in every state. */
export const focus = (s: Editor) => s.doing.kind === 'typing' ? 'field' : question(s) ? 'question' : 'grid'

const never = (value: never): never => { throw new Error(`Not handled: ${JSON.stringify(value)}`) }
const look = (at: CellId): Doing => ({ kind: 'looking', at })
const finish = (s: Editor, next: CellId): Editor => s.doing.kind === 'typing' ? { ...s, doing: look(next), made: s.made + 1, sending: [...s.sending, { id: s.made + 1, at: s.doing.at, text: s.doing.text }] } : { ...s, doing: look(next) }
/** The cell is not ours any more. What was typed becomes a question. */
const lose = (s: Editor, at: CellId, why: Question['why']): Editor => s.doing.kind === 'typing' && s.doing.at === at ? { ...s, doing: look(at), made: s.made + 1, questions: [...s.questions, { id: s.made + 1, at, text: s.doing.text, why }] } : s
const also = (list: readonly CellId[], at: CellId) => list.includes(at) ? list : [...list, at].sort((a, b) => a < b ? -1 : 1)

/** An event that changes nothing gives back the same state, so nobody is told and nothing is drawn. */
export function step(s: Editor, e: Event): Editor {
  const { doing } = s
  switch (e.kind) {
    case 'pick': return question(s) || s.gone.includes(e.at) || doing.kind === 'looking' && doing.at === e.at ? s : finish(s, e.at)
    case 'key': return doing.kind === 'typing' ? { ...s, doing: { ...doing, text: doing.text + e.letter } } : question(s) || !free(s, doing.at) ? s : { ...s, doing: { kind: 'typing', at: doing.at, text: e.letter, hold: 'asked' } }
    case 'erase': return doing.kind === 'typing' && doing.text !== '' ? { ...s, doing: { ...doing, text: doing.text.slice(0, -1) } } : s
    case 'enter': return doing.kind === 'typing' ? finish(s, doing.at) : s
    case 'escape': return doing.kind === 'typing' ? { ...s, doing: look(doing.at) } : s
    case 'leave': return question(s)?.id === e.id ? { ...s, questions: s.questions.slice(1) } : s
    case 'putIn': { const asked = question(s); return asked?.id === e.id && free(s, e.at) ? { ...s, questions: s.questions.slice(1), doing: { kind: 'typing', at: e.at, text: asked.text, hold: 'asked' } } : s }
    case 'held': return doing.kind === 'typing' && doing.at === e.at && doing.hold === 'asked' && s.online ? { ...s, doing: { ...doing, hold: 'mine' } } : s
    case 'theyHold': return s.others.includes(e.at) ? s : lose({ ...s, others: also(s.others, e.at) }, e.at, 'locked')
    case 'theyLetGo': return !s.others.includes(e.at) ? s : { ...s, others: s.others.filter((at) => at !== e.at) }
    case 'theyDelete': return s.gone.includes(e.at) ? s : lose({ ...s, gone: also(s.gone, e.at) }, e.at, 'deleted')
    case 'offline': return !s.online ? s : { ...s, online: false, doing: doing.kind === 'typing' ? { ...doing, hold: 'asked' } : doing }
    case 'online': return s.online ? s : { ...s, online: true }
    case 'accepted': return s.online && s.sending.some((w) => w.id === e.id) ? { ...s, sending: s.sending.filter((w) => w.id !== e.id) } : s
    case 'refused': { const text = s.online ? s.sending.find((w) => w.id === e.id) : undefined; return text ? { ...s, sending: s.sending.filter((w) => w.id !== e.id), questions: [...s.questions, { ...text, why: 'refused' }] } : s }
    default: return never(e)
  }
}
