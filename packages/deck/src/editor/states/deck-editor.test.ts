import { expect, it } from 'vitest'
import { deckEditor, dragOf, questionShown, writingAt, type DeckEditor, type EditorEvent } from './deck-editor.ts'
import { noKeys } from './dragging.ts'

type Step = (s: DeckEditor, e: EditorEvent) => DeckEditor
interface Meant { readonly slide: string; readonly shapes: readonly string[]; readonly writes: string | undefined; readonly asks: readonly string[] }
interface Case { readonly event: EditorEvent; readonly says: string; readonly meant: (m: Meant) => Meant }
const slides = ['one', 'two'] as const, shapes = ['a', 'b'] as const
const choiceOf = (slide: string, list: readonly string[]) => ({ slide, slides: [slide], shapes: list, cells: undefined })

function possible(s: DeckEditor): readonly Case[] {
  const { doing } = s, asked = questionShown(s), busy = asked !== undefined || doing.kind === 'dragging', none = (m: Meant): Meant => m, unless = (no: boolean, go: (m: Meant) => Meant) => (no ? none : go), list: Case[] = []
  for (const slide of slides) list.push({ event: { kind: 'choose', with: { kind: 'show', slide } }, says: `show ${slide}`, meant: unless(busy, (m) => ({ ...m, slide, shapes: m.slide === slide ? m.shapes : [], writes: undefined })) })
  for (const shape of shapes) {
    list.push({ event: { kind: 'choose', with: { kind: 'shapes', shapes: [shape] } }, says: `choose ${shape}`, meant: unless(busy, (m) => ({ ...m, shapes: [shape], writes: undefined })) })
    list.push({ event: { kind: 'write', at: `${s.choice.slide}/${shape}`, shape, cells: undefined }, says: `write ${shape}`, meant: unless(busy, (m) => ({ ...m, shapes: [shape], writes: `${m.slide}/${shape}` })) })
    list.push({ event: { kind: 'crop', shape }, says: `crop ${shape}`, meant: unless(busy, (m) => ({ ...m, shapes: [shape], writes: undefined })) })
  }
  list.push({ event: { kind: 'place', what: 'rect' }, says: 'place', meant: unless(busy, (m) => ({ ...m, writes: undefined })) })
  for (const held of [{ kind: 'move' }, { kind: 'crop', corner: 'n' }] as const) list.push({ event: { kind: 'drag', held, from: { x: 0, y: 0 } }, says: `drag ${held.kind}`, meant: unless(busy, (m) => ({ ...m, writes: undefined })) })
  list.push({ event: { kind: 'dragOn', with: { ...noKeys, to: { x: 9, y: 9 }, slack: 3 } }, says: 'on', meant: none }, { event: { kind: 'drop' }, says: 'drop', meant: none }, { event: { kind: 'stop' }, says: 'stop', meant: (m) => ({ ...m, writes: undefined }) })
  for (const late of [0, 1]) for (const text of ['', 'typed']) list.push({ event: { kind: 'taken', attempt: (doing.kind === 'writing' ? doing.attempt : 1) - late, message: 'Ben', text }, says: late === 1 ? 'taken late' : 'taken', meant: (m) => (m.writes === undefined || late === 1 ? m : { ...m, writes: undefined, asks: text === '' ? m.asks : [...m.asks, text] }) })
  list.push({ event: { kind: 'moved', choice: s.choice, writing: 'stays', message: '', text: '' }, says: 'moved', meant: none })
  list.push({ event: { kind: 'moved', choice: choiceOf(s.choice.slide, []), writing: 'gone', message: 'gone', text: 'typed' }, says: 'deleted', meant: (m) => ({ ...m, shapes: [], writes: undefined, asks: m.writes === undefined ? m.asks : [...m.asks, 'typed'] }) })
  if (s.questions.length < 2) list.push({ event: { kind: 'ask', question: { kind: 'refused', says: '', message: 'no', at: [] } }, says: 'ask', meant: (m) => ({ ...m, asks: [...m.asks, 'no'] }) })
  for (const q of s.questions) list.push({ event: { kind: 'answered', id: q.id }, says: 'answer', meant: (m) => (asked === q ? { ...m, asks: m.asks.slice(1) } : m) })
  return list
}
const told = (s: DeckEditor): readonly string[] => s.questions.map((q) => (q.kind === 'notSaved' ? q.text : q.message))
function broken(s: DeckEditor, m: Meant): string | undefined {
  if (s.choice.slide !== m.slide || s.choice.shapes.join() !== m.shapes.join()) return 'the choice is not what was chosen'
  if (writingAt(s) !== m.writes) return 'the caret is in another place'
  if (told(s).join() !== m.asks.join()) return 'a question or a typed text is lost'
  if (new Set(s.questions.map((q) => q.id)).size !== s.questions.length) return 'two questions have one name'
  if (s.doing.kind === 'cropping' && !s.choice.shapes.includes(s.doing.shape)) return 'a shape is cropped that is not chosen'
  if (s.doing.kind === 'dragging' && dragOf(s) === undefined) return 'a drag without a drag'
  return undefined
}
const short = (s: DeckEditor): string => JSON.stringify([s.choice, s.doing.kind === 'writing' ? s.doing.at : s.doing, told(s)])
function walk(step: Step): { readonly states: number; readonly wrong: string | undefined } {
  const first = deckEditor.start('one'), seen = new Set([short(first)]), queue: { readonly s: DeckEditor; readonly m: Meant; readonly path: string }[] = [{ s: first, m: { slide: 'one', shapes: [], writes: undefined, asks: [] }, path: '' }]
  for (let here = queue.pop(); here !== undefined; here = queue.pop()) {
    let ways = 0
    for (const { event, says, meant } of possible(here.s)) {
      const after = step(here.s, event), m = meant(here.m), wrong = broken(after, m), path = `${here.path}, ${says}`.slice(-160)
      if (wrong !== undefined) return { states: seen.size, wrong: `${wrong}, after${path}` }
      if (after !== here.s) ways++
      const key = short(after)
      if (!seen.has(key) && after.questions.length < 4) { seen.add(key); queue.push({ s: after, m, path }) }
    }
    if (ways === 0) return { states: seen.size, wrong: `there is no way on, after${here.path}` }
  }
  return { states: seen.size, wrong: undefined }
}
it('D12 keeps every promise in every state of a small version of the editor', () => {
  const { states, wrong } = walk(deckEditor.step)
  expect(wrong).toBeUndefined()
  expect(states).toBeGreaterThan(150)
})
const mistakes: readonly (readonly [string, Step])[] = [
  ['a late lock takes the next text box', (s, e) => (e.kind === 'taken' && s.doing.kind === 'writing' ? deckEditor.step(s, { ...e, attempt: s.doing.attempt }) : deckEditor.step(s, e))],
  ['a click chooses behind a question', (s, e) => (e.kind === 'choose' ? { ...deckEditor.step({ ...s, questions: [] }, e), questions: s.questions } : deckEditor.step(s, e))],
  ['a text that was typed is lost with its shape', (s, e) => (e.kind === 'moved' ? deckEditor.step(s, { ...e, text: '' }) : deckEditor.step(s, e))],
  ['an answer closes the question behind it', (s, e) => (e.kind === 'answered' && s.questions.length > 1 ? { ...s, questions: [] } : deckEditor.step(s, e))],
  ['a change of somebody else ends the typing', (s, e) => (e.kind === 'moved' && e.writing === 'stays' ? deckEditor.step(s, { kind: 'stop' }) : deckEditor.step(s, e))],
]
for (const [what, step] of mistakes) it(`D12 notices when ${what}`, () => { expect(walk(step).wrong).toBeDefined() })
